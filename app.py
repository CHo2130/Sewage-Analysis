"""공공하수처리시설 운영현황 분석 자동화 (Streamlit)
운영현황 원본(연도별 엑셀) + 기상청 강수량 → 분석 엑셀(표1~6, 차트) 다운로드
"""
import io
import re
import datetime as dt
import pandas as pd
import streamlit as st

from engine import parse, report, charts
import importlib
# 배포 서버가 코드 갱신 후에도 이전 engine 모듈을 메모리에 들고 있는 경우가 있어 매번 다시 불러옴
for _m in (parse, charts, report):
    importlib.reload(_m)

st.set_page_config(page_title='하수처리시설 운영분석', page_icon='💧', layout='wide')

STD = report.STD_TABLE
ITEMS = report.ITEMS

# ------------------------------------------------------------------ 사이드바: 분석 설정
with st.sidebar:
    st.header('⚙️ 분석 설정')
    name_in = st.text_input('처리시설명', placeholder='비워두면 원본 파일 제목에서 자동 입력',
                            help='예: 충청북도 단양군 단양 공공하수처리시설')
    cap = st.number_input('시설용량 (㎥/일)', min_value=0.0, value=4000.0, step=100.0, format='%.0f')

    st.subheader('계획(설계) 유입수질 (㎎/L)')
    st.caption('0으로 두면 미입력 처리 — 설계 대비 비율은 공란')
    plan = [st.number_input(it, min_value=0.0, value=0.0, step=1.0, format='%.3f' if it == 'T-P' else '%.1f', key=f'plan_{it}')
            for it in ITEMS]

    st.subheader('법정 방류수질 기준 (㎎/L)')
    region = st.selectbox('방류수 지역구분', list(STD.keys()), index=1,
                          help='하수도법 시행규칙 별표1 (1일 500㎥ 이상, 2021.1.1 이후 TOC 기준). 선택 후 값 직접 수정 가능')
    std = [st.number_input(it, min_value=0.0, value=float(STD[region][i]), step=0.1,
                           format='%.3f' if it == 'T-P' else '%.1f', key=f'std_{region}_{it}')
           for i, it in enumerate(ITEMS)]

    with st.expander('🗓️ 계절·하절기·동절기 기간 설정'):
        MON = list(range(1, 13))
        fm = lambda m: f'{m}월'
        st.caption('계절별 분석(표4·표5·표6)에 쓰이는 월 구분입니다. 계절끼리 월이 겹치면 안 됩니다.')
        season_months = {n: st.multiselect(n, MON, default=dv, format_func=fm, key=f'season_{n}')
                         for n, dv in report.DEFAULT_SEASON_MONTHS.items()}
        st.caption('하절기·동절기 분석표(차트 없음)에 쓰이는 기간입니다.')
        summer = st.multiselect('하절기', MON, default=report.DEFAULT_SUMMER, format_func=fm, key='summer')
        winter = st.multiselect('동절기', MON, default=report.DEFAULT_WINTER, format_func=fm, key='winter')
        st.caption('현재 설정: ' + ' / '.join(f'{n} {report.month_label(v)}' for n, v in season_months.items() if v)
                   + f' · 하절기 {report.month_label(summer)} · 동절기 {report.month_label(winter)}')

    with st.expander('고급 설정'):
        rain_th = st.number_input('강우 판정 강수량 (mm/일)', min_value=0.1, value=3.0, step=0.5,
                                  help='당일 강수량이 이 값 이상이면 강우시')
        impact_days = st.number_input('강우영향일 기간 (일)', min_value=0, max_value=10, value=2, step=1,
                                      help='강우시 다음날부터 이 일수 이내의 비강우일(강수량 < 판정값)을 강우영향일로 구분합니다. '
                                           '예) 2일: 어제 또는 그제가 강우시면 오늘은 강우영향일. 0이면 강우영향일 없음')
        toc_factor = st.number_input('TOC 환산계수 (TOC = COD × 계수)', min_value=0.0, value=0.625, step=0.005, format='%.3f',
                                     help='TOC 미측정 기간(예: 2020년)에만 적용')

# ------------------------------------------------------------------ 본문
st.title('💧 하수처리시설 운영현황 분석 자동화')
st.write('운영현황 원본 엑셀과 기상청 강수량 파일을 올리면 유입유량·유입수질·방류수질 분석 결과를 엑셀 파일로 만들어 줍니다.')

st.header('📂 데이터 업로드')
ops_files = st.file_uploader('1️⃣ 연도별 운영현황 엑셀 (여러 파일 선택 가능)', type=['xlsx'], accept_multiple_files=True,
                             help='하수도정보시스템 「유량및수질관리」 연도별 전체 자료 (.xlsx). 한 파일 안에 연도별 시트가 여러 개여도 모든 시트를 읽습니다.')
rain_files = st.file_uploader('2️⃣ 일별 강수량 파일 (여러 파일 선택 가능)', type=['xls', 'xlsx', 'csv', 'txt'], accept_multiple_files=True,
                              help='기상청 기상자료개방포털 → 기후통계분석 → 조건별통계 → 강수량(일) 다운로드 파일. 여러 파일·여러 시트도 모두 합쳐서 읽습니다.')


def _season_errors():
    errs = []
    for n, v in season_months.items():
        if not v:
            errs.append(f'계절 「{n}」에 월을 1개 이상 선택해 주세요.')
    seen = {}
    for n, v in season_months.items():
        for m in v:
            if m in seen:
                errs.append(f'{m}월이 「{seen[m]}」과 「{n}」에 중복 지정되었습니다.')
            seen[m] = n
    if not summer or not winter:
        errs.append('하절기·동절기에 월을 1개 이상 선택해 주세요.')
    both = sorted(set(summer) & set(winter))
    if both:
        errs.append(f"{'·'.join(map(str, both))}월이 하절기와 동절기에 중복 지정되었습니다.")
    return errs


@st.cache_data(show_spinner=False)
def _read_rain(b, fname):
    return parse.read_rain(io.BytesIO(b), fname)


season_errs = _season_errors()
for e in season_errs:
    st.error('기간 설정 오류: ' + e)

if st.button('🚀 분석 실행 및 엑셀 생성', type='primary', disabled=not (ops_files and rain_files) or bool(season_errs)):
    try:
        with st.spinner('원본 자료를 읽는 중…'):
            frames, raws, plants, srcs = [], [], [], []
            for f in ops_files:
                b = f.getvalue()
                sheets = parse.read_operation(io.BytesIO(b), f.name)
                for df, ws, plant, sname in sheets:
                    y = int(df.date.dt.year.mode()[0])
                    frames.append(df); raws.append((y, ws)); plants.append(plant)
                    srcs.append((f.name, sname, df.date.min(), df.date.max()))
            if not frames:
                st.error('운영현황 자료를 찾지 못했습니다.')
                st.stop()
            order = sorted(range(len(raws)), key=lambda i: (srcs[i][2], i))
            raws = [raws[i] for i in order]
            # 기간이 겹치는 시트 안내 (겹치는 날짜는 나중에 읽은 시트 값 사용)
            allr = pd.concat([pd.Series(1, index=fr.date.dropna().unique()) for fr in frames])
            dup = allr.index[allr.index.duplicated()].unique()
            if len(dup):
                st.warning(f'여러 파일·시트에 같은 날짜가 {len(dup)}일 있습니다 ({dup.min():%Y-%m-%d} ~ {dup.max():%Y-%m-%d}). '
                           '나중에 올린 파일(시트)의 값을 사용했습니다.')
            years = sorted({y for y, _ in raws})
            rains, stations = [], []
            for rf in rain_files:
                rdf, stn = _read_rain(rf.getvalue(), rf.name)
                rains.append(rdf)
                if stn and stn not in stations:
                    stations.append(stn)
            rain_df = pd.concat(rains, ignore_index=True)
            rain_df['date'] = pd.to_datetime(rain_df['date']).dt.normalize()
            rdup = rain_df.dropna(subset=['rain']).date.duplicated().sum()
            if rdup:
                st.info(f'강수량 자료에서 겹치는 날짜 {rdup}일은 먼저 읽은 값을 사용했습니다 (합산하지 않음).')
            rain_df = rain_df.dropna(subset=['date']).sort_values('date', kind='stable').groupby('date', as_index=False)['rain'].first()
            station = ', '.join(stations)
            daily = parse.combine(frames, rain_df, toc_factor)
        st.caption('읽은 운영자료: ' + ' · '.join(f'{a} [{b}] {c:%Y.%m}~{d:%Y.%m}' for a, b, c, d in srcs))
        name = name_in.strip() or next((p for p in plants if p), '공공하수처리시설')

        # 점검
        miss_rain = daily.date[~daily.date.isin(rain_df.date)]
        if len(miss_rain):
            st.warning(f'강수량 자료에 없는 날짜 {len(miss_rain)}일은 0mm로 처리했습니다 '
                       f'({miss_rain.min():%Y-%m-%d} ~ {miss_rain.max():%Y-%m-%d}). 강수량 파일 기간을 확인해 주세요.')
        miss_q = daily.q_in.isna().sum()
        if miss_q:
            st.warning(f'유입량이 비어 있는 날이 {miss_q}일 있습니다 (평균 계산에서 제외).')

        P = dict(name=name, cap=cap, plan=[v if v > 0 else None for v in plan], std=std, region=region,
                 rain_th=rain_th, impact_days=int(impact_days), toc_factor=toc_factor, station=station,
                 season_months=season_months, summer_months=summer, winter_months=winter)
        with st.spinner('분석 엑셀을 만드는 중… (30초 내외)'):
            xbytes = report.build(daily, raws, rain_df, P)
        st.session_state['result'] = dict(bytes=xbytes, name=name, daily=daily, P=P, years=years, station=station)
    except Exception as e:  # 사용자에게 원인 표시
        st.error(f'처리 중 오류가 발생했습니다: {e}')
        st.exception(e)

res = st.session_state.get('result')
if res:
    d, P = res['daily'].copy(), res['P']
    st.header('📊 분석 결과 미리보기')
    st.markdown(f"**{P['name']}** · 분석기간 {d.date.min():%Y.%m.%d} ~ {d.date.max():%Y.%m.%d} · 강수량 관측소 {res['station'] or '-'}")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric('분석 일수', f"{len(d):,}일")
    c2.metric('일평균 유입량', f"{d.q_in.mean():,.0f} ㎥/일")
    c3.metric('시설용량 대비', f"{d.q_in.mean() / P['cap']:.1%}" if P['cap'] else '-')
    c4.metric('일최대 유입량', f"{d.q_in.max():,.0f} ㎥/일")

    d['연도'] = d.date.dt.year
    d['강우구분'] = report.classify(d.rain.values, P['rain_th'], P.get('impact_days', 2))
    t = d.groupby('연도').agg(일평균=('q_in', 'mean'), 일최대=('q_in', 'max'), 방류량=('q_out', 'mean'),
                              BOD=('bod', 'mean'), TOC=('toc', 'mean'), SS=('ss', 'mean'), TN=('tn', 'mean'), TP=('tp', 'mean'))
    t.insert(2, '용량초과일', d[d.q_in > P['cap']].groupby('연도').size().reindex(t.index, fill_value=0))
    cnt = d.groupby(['연도', '강우구분']).size().unstack(fill_value=0)
    t = t.join(cnt)
    st.caption('연도별 요약 (유량 ㎥/일, 수질 ㎎/L 유입 평균, 강우구분 일수)')
    st.dataframe(t.style.format({c: '{:,.0f}' for c in ['일평균', '일최대', '방류량', '용량초과일', '강우시', '강우영향일', '청천시'] if c in t}
                                | {c: '{:,.1f}' for c in ['BOD', 'TOC', 'SS', 'TN']} | {'TP': '{:,.3f}'}), width='stretch')
    safe_name = re.sub(r'[\\/:*?"<>|]', '', P['name'])
    fname = f"{safe_name}_운영분석_{res['years'][0]}-{res['years'][-1]}.xlsx"
    st.download_button('📥 분석 엑셀 다운로드', data=res['bytes'], file_name=fname, type='primary',
                       mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    st.info('엑셀을 처음 열면 수식이 자동 계산됩니다. 시설용량·계획수질·방류기준은 엑셀의 「0_안내」 시트 노란 칸에서도 수정할 수 있습니다.')

with st.expander('ℹ️ 사용 방법 및 분석 기준'):
    st.markdown('''
**입력 자료**
- 운영현황: 하수도정보시스템 「유량및수질관리」 연도별 전체 자료(.xlsx). 여러 파일을 한 번에 올리거나, 한 파일 안에 연도별 시트로 나눠 담아도 됩니다.
- 강수량: 기상청 기상자료개방포털 일강수량 파일(.xls/.csv/.xlsx). 여러 파일·여러 시트도 합쳐서 읽습니다(겹치는 날짜는 합산하지 않음).

**분석 기준**
- 유입하수량: 실제유입량(반류수 제외)
- 강우시: 당일 강수량 ≥ 기준값(기본 3mm) / 강우영향일: 강우시가 아닌 날 중 직전 N일(기본 2일) 이내 강우시가 있는 날 / 청천시: 그 외
- 계절: 기본 봄 3~5월, 여름 6~8월, 가을 9~11월, 겨울 12~2월 (사이드바에서 변경 가능)
- 하절기·동절기: 기본 하절기 6~9월, 동절기 12~3월 (사이드바에서 변경 가능, 분석표만 제공)
- TOC 미측정 기간: TOC = COD × 환산계수(기본 0.625)

**결과 엑셀 시트**
0_안내 · 1_연도별 유입하수량 · 2_청천/강우 유입하수량 · 3_강우량별 · 4_계절별 · 5_유입수질 · 6_방류수질 · 일별통합데이터 · 원본
''')
