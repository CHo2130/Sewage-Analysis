"""운영분석 엑셀 생성
표 구성·서식: 매포 분석 양식(표1~5) + 방류수질(표6)
차트 서식: (샘플)공공하수처리시설 운영 분석_풍산.xlsx 의 일별 수질 차트
"""
import io
import copy
import datetime as dt
import numpy as np
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter as CL

from . import charts as CH

ITEMS = ['BOD', 'TOC', 'SS', 'T-N', 'T-P']
INF = ['bod', 'toc', 'ss', 'tn', 'tp']
SEASON = {12: '겨울', 1: '겨울', 2: '겨울', 3: '봄', 4: '봄', 5: '봄', 6: '여름', 7: '여름', 8: '여름', 9: '가을', 10: '가을', 11: '가을'}
SEASONS = [('봄', '3~5월'), ('여름', '6~8월'), ('가을', '9~11월'), ('겨울', '12~2월')]
DEFAULT_SEASON_MONTHS = {'봄': [3, 4, 5], '여름': [6, 7, 8], '가을': [9, 10, 11], '겨울': [12, 1, 2]}
DEFAULT_SUMMER = [6, 7, 8, 9]
DEFAULT_WINTER = [12, 1, 2, 3]


def classify(rain, rain_th, n_days):
    """강우시: 당일 ≥ 판정값 / 강우영향일: 비강우일 중 직전 n일 이내 강우시가 있는 날 / 청천시: 그 외"""
    r = pd.Series(rain).fillna(0).reset_index(drop=True)
    n = int(n_days or 0)
    if n > 0:
        prev = r.shift(1).rolling(n, min_periods=1).max().fillna(0)
    else:
        prev = pd.Series(0.0, index=r.index)
    return np.where(r >= rain_th, '강우시', np.where(prev >= rain_th, '강우영향일', '청천시'))


def month_label(months):
    """[12,1,2] → '12~2월', [6,7,8,9] → '6~9월', [3,5,7] → '3·5·7월'"""
    ms = sorted(set(int(m) for m in months))
    if not ms:
        return '-'
    if len(ms) == 12:
        return '1~12월'
    # 연속 구간(12→1 넘어가는 경우 포함) 찾기: 시작월 = 앞달이 포함되지 않은 달
    starts = [m for m in ms if ((m - 2) % 12) + 1 not in ms]
    if len(starts) == 1:
        a = starts[0]
        b = ((a - 1 + len(ms) - 1) % 12) + 1
        return f'{a}월' if a == b else f'{a}~{b}월'
    order = sorted(ms, key=lambda m: (m - starts[0]) % 12)
    return '·'.join(map(str, order)) + '월'


def season_spec(P):
    """[(계절명, 월목록, 표기)] 및 월→계절 dict"""
    sm = P.get('season_months') or DEFAULT_SEASON_MONTHS
    spec = [(n, list(sm[n]), month_label(sm[n])) for n in ['봄', '여름', '가을', '겨울']]
    mp = {m: n for n, ms, _ in spec for m in ms}
    return spec, mp
STD_TABLE = {'Ⅰ': [5, 15, 10, 20, 0.2], 'Ⅱ': [5, 15, 10, 20, 0.3], 'Ⅲ': [10, 25, 10, 20, 0.5], 'Ⅳ': [10, 25, 10, 20, 2.0]}

# ------------------------------------------------------------------ 서식 (양식 파일과 동일)
AR = 'Arial'
_b = Side(style='thin', color='B7B7B7')
BOX = Border(left=_b, right=_b, top=_b, bottom=_b)
def _fill(c): return PatternFill('solid', fgColor=c)
ST = {
    'title': dict(font=Font(name=AR, size=13, bold=True)),
    'unit': dict(font=Font(name=AR, size=9, italic=True, color='595959'), alignment=Alignment(horizontal='right')),
    'sec': dict(font=Font(name=AR, size=10, bold=True, color='1F4E78')),
    'hdr': dict(font=Font(name=AR, size=9, bold=True, color='FFFFFF'), fill=_fill('1F4E78'),
                alignment=Alignment(horizontal='center', vertical='center', wrap_text=True), border=BOX),
    'band': dict(font=Font(name=AR, size=9, bold=True), fill=_fill('D9E1F2'),
                 alignment=Alignment(horizontal='center', vertical='center'), border=BOX),
    'lbl': dict(font=Font(name=AR, size=9), fill=_fill('F2F2F2'), alignment=Alignment(horizontal='left', vertical='center'), border=BOX),
    'lblc': dict(font=Font(name=AR, size=9, bold=True), alignment=Alignment(horizontal='center', vertical='center'), border=BOX),
    'num': dict(font=Font(name=AR, size=9), alignment=Alignment(horizontal='center', vertical='center'), border=BOX),
    'avg': dict(font=Font(name=AR, size=9), fill=_fill('FCE4D6'), alignment=Alignment(horizontal='center', vertical='center'), border=BOX),
    'avgl': dict(font=Font(name=AR, size=9), fill=_fill('FCE4D6'), alignment=Alignment(horizontal='left', vertical='center'), border=BOX),
    'avgb': dict(font=Font(name=AR, size=9, bold=True), fill=_fill('FCE4D6'), alignment=Alignment(horizontal='center', vertical='center'), border=BOX),
    'note': dict(font=Font(name=AR, size=8, italic=True, color='808080'), alignment=Alignment(horizontal='left', wrap_text=False)),
    'info': dict(font=Font(name=AR, size=9), fill=_fill('F2F2F2')),
    'plain': dict(font=Font(name=AR, size=9)),
    'input': dict(font=Font(name=AR, size=9, color='0000FF'), fill=_fill('FFFF00')),
    'hint': dict(font=Font(name=AR, size=8, italic=True, color='808080')),
    'small': dict(font=Font(name=AR, size=8, color='808080')),
    'db': dict(font=Font(name=AR, size=9)),
}


def put(ws, r, c, v=None, st='num', nf=None):
    cell = ws.cell(r, c)
    cell.value = v
    for k, val in ST[st].items():
        setattr(cell, k, copy.copy(val))
    if nf:
        cell.number_format = nf
    return cell


def merge(ws, r1, c1, r2, c2, v, st):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            put(ws, r, c, None, st)
    if (r1, c1) != (r2, c2):
        ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    ws.cell(r1, c1).value = v
    return ws.cell(r1, c1)


# ------------------------------------------------------------------ 본체
def build(daily, raw_sheets, rain_df, params):
    """
    daily: parse.combine() 결과
    raw_sheets: [(연도, openpyxl Worksheet)]  — 원본 시트로 복사
    params: dict(name, cap, plan[5], std[5], region, rain_th, toc_factor, station)
    반환: xlsx bytes
    """
    P = dict(params)
    name = P['name']
    SPEC, SMAP = season_spec(P)
    NIMP = int(P.get('impact_days', 2) if P.get('impact_days') is not None else 2)
    SUMMER = sorted(P.get('summer_months') or DEFAULT_SUMMER)
    WINTER = sorted(P.get('winter_months') or DEFAULT_WINTER)
    SUM_L, WIN_L = month_label(SUMMER), month_label(WINTER)
    season_txt = ', '.join(f'{n} {l}' for n, _, l in SPEC)
    unassigned = [m for m in range(1, 13) if m not in SMAP]
    if unassigned:
        season_txt += f" (미지정: {'·'.join(map(str, unassigned))}월 → 계절 분석 제외)"
    years = sorted(daily.date.dt.year.unique().tolist())
    ny = len(years)
    N = len(daily)
    R1 = N + 1
    DB = '일별통합데이터'
    def dbr(c): return f'{DB}!${c}$2:${c}${R1}'
    INFO = "'0_안내'"
    CAP = f"{INFO}!$C$5"
    def PL(i): return f"{INFO}!$C${25 + i}"
    def SD(i): return f"{INFO}!$C${33 + i}"
    RTH = f"{INFO}!$C$13"
    NIM = f"{INFO}!$C$14"

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    store = {}          # 차트 캐시용 (시트, 셀) -> 값
    charts = []

    # ============================================================ 0_안내
    ws = wb.create_sheet('0_안내')
    ws.merge_cells('A1:D1')
    put(ws, 1, 1, f'{name} 유입·방류 특성 분석 - 분석조건 및 가정', 'title')
    put(ws, 3, 1, '1. 처리시설 기본정보', 'sec')
    put(ws, 5, 1, '시설용량(㎥/일)', 'info'); put(ws, 5, 3, P['cap'], 'input', '#,##0'); put(ws, 5, 4, '사이트 입력값 (수정 시 전체 재계산)', 'hint')
    put(ws, 6, 1, '처리대상 시설', 'info'); put(ws, 6, 3, name, 'plain')
    put(ws, 7, 1, '분석기간', 'info')
    put(ws, 7, 3, f"{daily.date.min():%Y-%m-%d} ~ {daily.date.max():%Y-%m-%d} ({N}일)", 'plain')
    put(ws, 9, 1, '2. 유입하수량 산정 기준', 'sec')
    put(ws, 10, 1, '기준 컬럼', 'info'); put(ws, 10, 3, '실제유입량(반류수 제외, ㎥/일)', 'plain')
    put(ws, 12, 1, '3. 강우시/청천시/강우영향일 구분 기준 (표2·표4 적용)', 'sec')
    put(ws, 13, 1, '강우 판정 강수량(mm/일)', 'info'); put(ws, 13, 3, P['rain_th'], 'input', '0.0'); put(ws, 13, 4, '당일 강수량이 이 값 이상이면 강우시', 'hint')
    put(ws, 14, 1, '강우영향일 기간(일)', 'info'); put(ws, 14, 3, NIMP, 'input', '0')
    put(ws, 14, 4, '강우시 다음날부터 이 일수 이내의 비강우일(강수량 < 판정값)을 강우영향일로 구분 (0이면 미적용)', 'hint')
    put(ws, 15, 1, '청천시', 'info'); put(ws, 15, 3, '위 두 경우를 제외한 나머지 전체', 'plain')
    put(ws, 17, 1, '4. 강우량 구간별 기준 (표3 적용)', 'sec')
    for k, (a, b, h) in enumerate([('청천시(구간최소값 미만)', '당일 강수량 < 3mm', ''), ('강우시 3mm 이상', '당일 강수량 ≥ 3mm', '누적(포함) 기준'),
                                   ('강우시 6mm 이상', '당일 강수량 ≥ 6mm', '누적(포함) 기준'), ('강우시 9mm 이상', '당일 강수량 ≥ 9mm', '누적(포함) 기준')]):
        put(ws, 18 + k, 1, a, 'info'); put(ws, 18 + k, 3, b, 'plain'); put(ws, 18 + k, 4, h, 'hint')
    put(ws, 23, 1, '5. 설계 유입수질 기준값 (표5 비율 계산용)', 'sec')
    put(ws, 24, 1, '항목', 'hdr'); put(ws, 24, 2, None, 'hdr'); put(ws, 24, 3, '설계기준(㎎/L)', 'hdr')
    for i, it in enumerate(ITEMS):
        put(ws, 25 + i, 1, f'{it} (㎎/L)', 'info'); put(ws, 25 + i, 2, None, 'info')
        v = P['plan'][i]
        put(ws, 25 + i, 3, v if v not in (None, 0, 0.0) else None, 'input', '#,##0.0##')
        put(ws, 25 + i, 4, '미입력 시 비율(%) 계산은 공란 처리', 'hint')
    put(ws, 31, 1, f"6. 법정 방류수질 기준 (표6 비율·초과일수 계산용, {P['region']}지역)", 'sec')
    put(ws, 32, 1, '항목', 'hdr'); put(ws, 32, 2, None, 'hdr'); put(ws, 32, 3, '방류기준(㎎/L)', 'hdr')
    for i, it in enumerate(ITEMS):
        put(ws, 33 + i, 1, f'{it} (㎎/L)', 'info'); put(ws, 33 + i, 2, None, 'info')
        put(ws, 33 + i, 3, P['std'][i], 'input', '#,##0.0##')
        put(ws, 33 + i, 4, '공공하수처리시설 방류수 수질기준 (하수도법 시행규칙 별표1)', 'hint')
    put(ws, 39, 1, '7. 자료 출처 및 처리', 'sec')
    conv_years = sorted(daily.loc[daily.get('toc_conv', pd.Series(False, index=daily.index)).fillna(False), 'date'].dt.year.unique().tolist())
    notes = [('강수량', f"기상청 기상자료개방포털 {P.get('station') or ''} 관측소 일강수량 (무강수일은 0mm 처리)"),
             ('운영자료', f'{name} 유량및수질관리 연도별 자료 (원본_연도 시트)'),
             ('TOC 환산', (f"{', '.join(map(str, conv_years))}년 TOC 미측정 → TOC = COD × {P['toc_factor']} 환산값 적용" if conv_years else '전 기간 TOC 실측값 사용')),
             ('계절 구분', season_txt),
             ('하절기·동절기', f'하절기 {SUM_L}, 동절기 {WIN_L} (연도는 해당 일자의 달력연도 기준)')]
    for k, (a, b) in enumerate(notes):
        put(ws, 40 + k, 1, a, 'info'); put(ws, 40 + k, 3, b, 'plain')
    ws.column_dimensions['A'].width = 26; ws.column_dimensions['B'].width = 2
    ws.column_dimensions['C'].width = 34; ws.column_dimensions['D'].width = 34
    ws.sheet_view.showGridLines = False

    # ============================================================ 일별통합데이터 (먼저 계산값 준비)
    d = daily.copy()
    d['year'] = d.date.dt.year; d['month'] = d.date.dt.month; d['season'] = d.month.map(SMAP).fillna('')
    d['jg'] = np.where(d.month.isin(SUMMER), '하절기', np.where(d.month.isin(WINTER), '동절기', '기타'))
    r = d.rain.fillna(0)
    d['cls'] = classify(r, P['rain_th'], NIMP)
    avg_all = round(d.q_in.mean())
    d['half'] = [f'{x:%y}.{x.month:02d}' if (x.day == 1 and x.month in (1, 7)) else '' for x in d.date]
    d['mlab'] = [f'{x.month}월' if x.day == 1 else '' for x in d.date]

    # ============================================================ 표 1
    S1 = '1_연도별_유입하수량'
    ws = wb.create_sheet(S1)
    lc = ny + 2  # 평균 열
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=lc - 1)
    put(ws, 1, 1, f'[표 1] {name} 연도별 유입하수량(전체)', 'title'); put(ws, 1, lc, '(단위: ㎥/일, %, 일)', 'unit')
    put(ws, 3, 1, '구  분', 'hdr')
    for j, y in enumerate(years): put(ws, 3, 2 + j, f'{y}년', 'hdr')
    put(ws, 3, lc, '평균', 'hdr')
    rows = [('일평균(㎥/일)', lambda y: f'=AVERAGEIFS({dbr("F")},{dbr("B")},{y})', '#,##0'),
            ('일평균/시설용량(%)', None, '0.0%'),
            ('일최대(㎥/일)', lambda y: f'=_xlfn.MAXIFS({dbr("F")},{dbr("B")},{y})', '#,##0'),
            ('시설용량 초과일수(일)', lambda y: f'=COUNTIFS({dbr("B")},{y},{dbr("F")},">"&{CAP})', '0.0')]
    for k, (lab, f, nf) in enumerate(rows):
        rr = 4 + k
        put(ws, rr, 1, lab, 'lbl')
        for j, y in enumerate(years):
            v = f(y) if f else f'={CL(2+j)}4/{CAP}'
            put(ws, rr, 2 + j, v, 'num', nf)
        put(ws, rr, lc, f'=AVERAGE(B{rr}:{CL(lc-1)}{rr})', 'avg', nf)
    ws.merge_cells(start_row=9, start_column=1, end_row=9, end_column=lc)
    put(ws, 9, 1, "※ 유입하수량은 실제유입량(반류수 제외) 기준. 시설용량은 '0_안내' 시트 입력값을 참조.", 'note')
    lab_c = lc + 2
    labs = ['유입하수량', f'전기간 평균 유입하수량({years[0]}~{years[-1]})', '시설용량', '강우량']
    lab_refs = []
    for k, t in enumerate(labs):
        put(ws, 11, lab_c + k, t, 'small'); store[(S1, 11, lab_c + k)] = t
        lab_refs.append(f"'{S1}'!${CL(lab_c+k)}$11")
    charts.append(dict(kind='line5', sheet=S1, frm=(0, 11), to=(lc, 36),
                       lines=[(lab_refs[0], dbr('F'), 'eff'), (lab_refs[1], dbr('AD'), 'avg'), (lab_refs[2], dbr('M'), 'plan')],
                       rain=(lab_refs[3], dbr('E')), cat=dbr('AG'), ymax=_nice(max(d.q_in.max(), P['cap']) * 1.2),
                       shape=[f'일별 유입하수량 ({years[0]}~{years[-1]})', '유입하수량', '(㎥/일)', '강우량', '(mm/일)']))
    ws.column_dimensions['A'].width = 22
    for j in range(ny + 1): ws.column_dimensions[CL(2 + j)].width = 12
    ws.sheet_view.showGridLines = False

    # ============================================================ 표 2
    ws = wb.create_sheet('2_청천강우_유입하수량')
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=lc - 1)
    put(ws, 1, 1, f'[표 2] {name} 연도별·강우사상별 유입하수량', 'title'); put(ws, 1, lc, '(단위: ㎥/일, 일)', 'unit')
    rr = 3
    for band, key in [('청  천  시', '청천시'), ('강 우 영 향 일', '강우영향일'), ('강  우  시', '강우시'),
                      ('강우시 + 강우영향일', '<>청천시')]:
        merge(ws, rr, 1, rr, lc, band, 'band')
        put(ws, rr + 1, 1, '구  분', 'hdr')
        for j, y in enumerate(years): put(ws, rr + 1, 2 + j, f'{y}년', 'hdr')
        put(ws, rr + 1, lc, '평균', 'hdr')
        spec = [('유입하수량 평균(㎥/일)', f'=AVERAGEIFS({dbr("F")},{dbr("B")},{{y}},{dbr("G")},"{key}")', '#,##0'),
                ('유입하수량 최대(㎥/일)', f'=IFERROR(_xlfn.MAXIFS({dbr("F")},{dbr("B")},{{y}},{dbr("G")},"{key}"),0)', '#,##0'),
                ('시설용량 초과일수(일)', f'=COUNTIFS({dbr("B")},{{y}},{dbr("G")},"{key}",{dbr("F")},">"&{CAP})', '0.0')]
        for k, (lab, f, nf) in enumerate(spec):
            r2 = rr + 2 + k
            put(ws, r2, 1, lab, 'lbl')
            for j, y in enumerate(years):
                put(ws, r2, 2 + j, ('=IFERROR(' + f[1:].replace('{y}', str(y)) + ',"-")') if k == 0 else f.replace('{y}', str(y)), 'num', nf)
            put(ws, r2, lc, f'=IFERROR(AVERAGE(B{r2}:{CL(lc-1)}{r2}),"-")', 'avg', nf)
        rr += 6
    ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=lc)
    put(ws, rr, 1, "※ 강우시/강우영향일/청천시 정의는 '0_안내' 시트 참조. 「강우시 + 강우영향일」은 청천시를 제외한 전체 일자 기준.", 'note')
    ws.column_dimensions['A'].width = 22
    for j in range(ny + 1): ws.column_dimensions[CL(2 + j)].width = 12
    ws.sheet_view.showGridLines = False

    # ============================================================ 표 3
    ws = wb.create_sheet('3_강우별_유입하수량')
    ws.merge_cells('A1:F1')
    put(ws, 1, 1, f'[표 3] {name} 강우량별 유입하수량', 'title'); put(ws, 1, 7, '(단위: ㎥/일)', 'unit')
    merge(ws, 3, 1, 4, 1, '구  분', 'hdr'); merge(ws, 3, 2, 4, 2, '전 기 간', 'hdr'); merge(ws, 3, 3, 4, 3, '청 천 시', 'hdr')
    merge(ws, 3, 4, 3, 6, '강 우 시', 'hdr'); merge(ws, 3, 7, 4, 7, '비고', 'hdr')
    for k, t in enumerate(['3mm 이상', '6mm 이상', '9mm 이상']): put(ws, 4, 4 + k, t, 'hdr')
    for j, y in enumerate(years):
        rr = 5 + j
        put(ws, rr, 1, f'{y}년', 'lbl')
        put(ws, rr, 2, f'=IFERROR(AVERAGEIFS({dbr("F")},{dbr("B")},{y}),"-")', 'num', '#,##0')
        for k, crit in enumerate(['"<3"', '">=3"', '">=6"', '">=9"']):
            put(ws, rr, 3 + k, f'=IFERROR(AVERAGEIFS({dbr("F")},{dbr("B")},{y},{dbr("E")},{crit}),"-")', 'num', '#,##0')
        put(ws, rr, 7, None, 'num')
    ra = 5 + ny
    put(ws, ra, 1, '평  균', 'avgb')
    for k in range(5): put(ws, ra, 2 + k, f'=IFERROR(AVERAGE({CL(2+k)}5:{CL(2+k)}{ra-1}),"-")', 'avgb', '#,##0')
    put(ws, ra, 7, None, 'avgb')
    ws.merge_cells(start_row=ra + 2, start_column=1, end_row=ra + 2, end_column=7)
    put(ws, ra + 2, 1, "※ 전기간은 해당 연도 전체 일자 평균. 청천시/강우시 구간은 당일 강수량 기준 누적(포함) 구간입니다. '0_안내' 시트 참조.", 'note')
    for c in 'ABCDEFG': ws.column_dimensions[c].width = 14
    ws.sheet_view.showGridLines = False

    # ============================================================ 표 4
    S4 = '4_계절별_유입하수량'
    ws = wb.create_sheet(S4)
    ws.merge_cells('A1:E1')
    put(ws, 1, 1, f'[표 4] {name} 계절별 유입하수량 분석', 'title'); put(ws, 1, 6, '(단위: ㎥/일, %)', 'unit')
    put(ws, 1, 8, '[차트용 데이터]', 'hint')
    cls_cols = [('전기간', None), ('우천일(강우시)', '강우시'), ('강우영향일', '강우영향일'), ('청천일', '청천시')]
    for c, t in enumerate(['구  분'] + [x[0] for x in cls_cols] + ['비고'], 1): put(ws, 3, c, t, 'hdr')
    for c, t in enumerate(['구  분', '시설용량'] + [x[0] for x in cls_cols], 8):
        put(ws, 3, c, t, 'hdr'); store[(S4, 3, c)] = t
    for s, (sname, _, slab) in enumerate(SPEC):
        rr = 4 + 2 * s
        merge(ws, rr, 1, rr + 1, 1, f'{sname}\n({slab})', 'lblc')
        ws.cell(rr, 1).alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        for k, (lab, key) in enumerate(cls_cols):
            crit = f',{dbr("G")},"{key}"' if key else ''
            put(ws, rr, 2 + k, f'=IFERROR(AVERAGEIFS({dbr("F")},{dbr("D")},"{sname}"{crit}),"-")', 'num', '#,##0')
            put(ws, rr + 1, 2 + k, f'=IFERROR({CL(2+k)}{rr}/{CAP},"-")', 'num', '0.0%')
        put(ws, rr, 6, '유입량(㎥/일)', 'num'); put(ws, rr + 1, 6, '시설용량 대비 비율', 'num')
        hr = 4 + s
        put(ws, hr, 8, sname, 'num', '#,##0'); store[(S4, hr, 8)] = sname
        put(ws, hr, 9, f'={CAP}', 'num', '#,##0'); store[(S4, hr, 9)] = P['cap']
        for k, (lab, key) in enumerate(cls_cols):
            put(ws, hr, 10 + k, f'={CL(2+k)}{rr}', 'num', '#,##0')
            sel = d[(d.season == sname) & ((d.cls == key) if key else True)]
            store[(S4, hr, 10 + k)] = float(sel.q_in.mean()) if len(sel) else None
    ws.merge_cells('A13:F13')
    put(ws, 13, 1, "※ 우천일/강우영향일/청천일 정의는 '0_안내' 시트 참조. 비율은 시설용량 대비임.", 'note')
    charts.append(dict(kind='bar', sheet=S4, frm=(0, 14), to=(7, 34), cat=f"'{S4}'!$H$4:$H$7",
                       series=[(f"'{S4}'!${c}$3", f"'{S4}'!${c}$4:${c}$7", col) for c, col in
                               [('I', 'C0504D'), ('J', '1F3864'), ('K', '2E75B6'), ('L', '8EB4E3'), ('M', 'C5D9F1')]],
                       ymax=_nice(max([P['cap']] + [v for (s_, r_, c_), v in store.items() if s_ == S4 and c_ >= 10 and isinstance(v, float)]) * 1.15)))
    # 하절기·동절기 유입하수량 (표만)
    rr = 37
    ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=9)
    put(ws, rr, 1, f'[하절기·동절기 유입하수량] 하절기 {SUM_L} / 동절기 {WIN_L}', 'band')
    merge(ws, rr + 1, 1, rr + 2, 1, '구  분', 'hdr')
    merge(ws, rr + 1, 2, rr + 1, 5, f'하절기 ({SUM_L})', 'hdr')
    merge(ws, rr + 1, 6, rr + 1, 9, f'동절기 ({WIN_L})', 'hdr')
    for k, t in enumerate(['평균', '최대', '최소', '용량대비'] * 2):
        put(ws, rr + 2, 2 + k, t, 'hdr')
    r2 = rr + 3
    for lab, yc in [(f'{y}년', f',{dbr("B")},{y}') for y in years] + [(f'전기간({years[0]}~{years[-1]})', '')]:
        st_, stl = ('avg', 'avgl') if yc == '' else ('num', 'lbl')
        put(ws, r2, 1, lab, stl)
        for j, key in enumerate(['하절기', '동절기']):
            c0 = 2 + 4 * j
            crit = f'{dbr("AH")},"{key}"{yc}'
            put(ws, r2, c0, f'=IFERROR(AVERAGEIFS({dbr("F")},{crit}),"-")', st_, '#,##0')
            put(ws, r2, c0 + 1, f'=IF(COUNTIFS({crit},{dbr("F")},">=0")=0,"-",_xlfn.MAXIFS({dbr("F")},{crit}))', st_, '#,##0')
            put(ws, r2, c0 + 2, f'=IF(COUNTIFS({crit},{dbr("F")},">=0")=0,"-",_xlfn.MINIFS({dbr("F")},{crit}))', st_, '#,##0')
            put(ws, r2, c0 + 3, f'=IFERROR({CL(c0)}{r2}/{CAP},"-")', st_, '0.0%')
        r2 += 1
    ws.merge_cells(start_row=r2, start_column=1, end_row=r2, end_column=9)
    put(ws, r2, 1, "※ 하절기·동절기 기간은 사이트에서 설정한 값이며, 동절기의 연도는 해당 일자의 달력연도 기준입니다. 용량대비는 평균/시설용량.", 'note')
    ws.column_dimensions['A'].width = 16
    for c in 'BCDEFG': ws.column_dimensions[c].width = 14
    for c, w in zip('HIJKLM', [10, 11, 11, 13, 12, 11]): ws.column_dimensions[c].width = w
    ws.sheet_view.showGridLines = False

    # ============================================================ 표 5 / 표 6
    def quality(kind):
        eff = kind == 'out'
        sname = '6_방류수질' if eff else '5_유입수질'
        ws = wb.create_sheet(sname)
        cols = 'OPQRS' if eff else 'HIJKL'
        REF = SD if eff else PL
        word = '방류' if eff else '유입'
        refname = '법정 방류수질 기준' if eff else '설계 유입수질'
        ratio = '기준대비' if eff else '설계대비'
        ws.merge_cells('A1:F1')
        put(ws, 1, 1, f"[표 {6 if eff else 5}] {name} {word}수질 분석", 'title'); put(ws, 1, 7, '(단위: ㎎/L, %)', 'unit')

        def head(rr, first='구  분', last='비고'):
            for c, t in enumerate([first] + ITEMS + [last], 1): put(ws, rr, c, t, 'hdr')

        def refrow(rr):
            put(ws, rr, 1, refname, 'lbl')
            for k in range(5): put(ws, rr, 2 + k, f'=IF({REF(k)}="","",{REF(k)})', 'num', '#,##0.000' if k == 4 else '#,##0.0')
            put(ws, rr, 7, None, 'num')

        def pair(rr, lab, crit, refr, st='num', stl='lbl', note=None):
            put(ws, rr, 1, f'{lab} 평균수질', stl); put(ws, rr + 1, 1, f'{lab} 비율(%, {ratio})', stl)
            for k in range(5):
                col = cols[k]
                f = f'=AVERAGE({dbr(col)})' if crit is None else f'=AVERAGEIFS({dbr(col)}{crit})'
                put(ws, rr, 2 + k, f'=IFERROR({f[1:]},"-")', st, '#,##0.000' if k == 4 else '#,##0.0')
                put(ws, rr + 1, 2 + k, f'=IFERROR({CL(2+k)}{rr}/{CL(2+k)}${refr},"")', st, '0.0%')
            put(ws, rr, 7, note, st); put(ws, rr + 1, 7, None, st)

        # [1]
        merge(ws, 3, 1, 3, 7, f'[1] 전기간 · 강우시 · 비강우시 {word}수질', 'band')
        head(4); refrow(5)
        pair(6, '전기간', None, 5)
        pair(8, '강우시', f',{dbr("G")},"강우시"', 5)
        pair(10, '비강우시', f',{dbr("G")},"<>강우시"', 5)
        ws.merge_cells('A12:G12')
        put(ws, 12, 1, f"※ 강우시: 당일 강수량≥기준치 / 비강우시: 청천시+강우영향일. {'비율은 법정 방류수질 기준 대비.' if eff else '설계수질 미입력 시 비율은 공란.'}", 'note')
        # [2]
        merge(ws, 14, 1, 14, 7, f"[2] 연도별 평균 {word}수질 및 {'방류기준' if eff else '설계기준'} 대비 비율", 'band')
        head(15); refrow(16)
        rr = 17
        for y in years:
            pair(rr, f'{y}년', f',{dbr("B")},{y}', 16)
            rr += 2
        if ny >= 3:
            y0 = years[-3]
            pair(rr, f'과거 3년({y0}~{years[-1]}) 평균', f',{dbr("B")},">="&{y0},{dbr("B")},"<="&{years[-1]}', 16, 'avg', 'avgl'); rr += 2
        pair(rr, f'과거 {ny}년({years[0]}~{years[-1]}) 평균', f',{dbr("B")},">="&{years[0]},{dbr("B")},"<="&{years[-1]}', 16, 'avg', 'avgl'); rr += 2
        cv = f" ※ TOC 미측정 연도({', '.join(map(str, conv_years))})는 TOC=COD×{P['toc_factor']} 환산" if conv_years else ''
        ws.merge_cells(start_row=rr + 1, start_column=1, end_row=rr + 1, end_column=7)
        put(ws, rr + 1, 1, f"※ {refname}은 '0_안내' 시트에서 입력합니다.{cv}", 'note')
        # [3] 계절별
        rr += 3
        merge(ws, rr, 1, rr, 7, f'[3] 계절별 평균 {word}수질 및 {"방류기준" if eff else "설계기준"} 대비 비율 ({ny}년 평균)', 'band')
        head(rr + 1); refrow(rr + 2); ref3 = rr + 2
        rr += 3
        for sn, _, sm in SPEC:
            pair(rr, sn, f',{dbr("D")},"{sn}"', ref3, note=sm)
            rr += 2
        ws.merge_cells(start_row=rr + 1, start_column=1, end_row=rr + 1, end_column=7)
        put(ws, rr + 1, 1, f'※ 계절별 평균은 {years[0]}~{years[-1]}년 해당 계절 일자료 전체 평균', 'note')
        rr += 3
        # [4] 하절기·동절기 (표만)
        merge(ws, rr, 1, rr, 7, f'[4] 하절기({SUM_L})·동절기({WIN_L}) 평균 {word}수질 및 {"방류기준" if eff else "설계기준"} 대비 비율', 'band')
        head(rr + 1); refrow(rr + 2); ref4 = rr + 2
        rr += 3
        for key, lab in [('하절기', SUM_L), ('동절기', WIN_L)]:
            pair(rr, f'{key} 전기간', f',{dbr("AH")},"{key}"', ref4, 'avg', 'avgl', note=lab); rr += 2
        for y in years:
            for key, lab in [('하절기', SUM_L), ('동절기', WIN_L)]:
                pair(rr, f'{y}년 {key}', f',{dbr("B")},{y},{dbr("AH")},"{key}"', ref4, note=lab); rr += 2
        ws.merge_cells(start_row=rr + 1, start_column=1, end_row=rr + 1, end_column=7)
        put(ws, rr + 1, 1, f"※ 하절기·동절기 기간은 사이트 설정값. 연도는 일자의 달력연도 기준(예: {years[-1]}년 동절기 = {years[-1]}년 {'·'.join(map(str, WINTER))}월 일자).", 'note')
        rr += 3
        sec = 5
        if eff:
            merge(ws, rr, 1, rr, 7, '[5] 법정 방류수질 기준 초과일수 (일)', 'band')
            for c, t in enumerate(['구  분'] + ITEMS + ['측정일수'], 1): put(ws, rr + 1, c, t, 'hdr')
            refrow(rr + 2); rref = rr + 2
            r2 = rr + 3
            groups = [(f'{y}년', f'{dbr("B")},{y}') for y in years] + [(f'강우시 ({ny}년)', f'{dbr("G")},"강우시"'),
                     (f'강우영향일 ({ny}년)', f'{dbr("G")},"강우영향일"'), (f'청천시 ({ny}년)', f'{dbr("G")},"청천시"'), (f'합계 ({ny}년)', None)]
            for lab, crit in groups:
                st, stl = ('avg', 'avgl') if crit is None else ('num', 'lbl')
                put(ws, r2, 1, lab, stl)
                cc = f',{crit}' if crit else ''
                for k in range(5):
                    put(ws, r2, 2 + k, f'=COUNTIFS({dbr(cols[k])},">"&{CL(2+k)}${rref}{cc})', st, '0')
                put(ws, r2, 7, f'=COUNTIFS({dbr(cols[0])},">=0"{cc})', st, '0')
                r2 += 1
            rr = r2 + 1
            sec = 6
        # 5년 일별 BOD·T-N 차트
        merge(ws, rr, 1, rr, 7, f'[{sec}] 일별 {word}수질 및 강우량 추이 ({years[0]}~{years[-1]})', 'band')
        if eff:
            names = ['BOD 방류기준', 'BOD 방류수질', 'T-N 방류기준', 'T-N 방류수질', '강우량']
            src = [('Y', 'plan'), ('O', 'inf'), ('AB', 'std'), ('R', 'eff')]
            ymax = _nice(max(d.etn.max(), d.ebod.max(), P['std'][3] or 0, P['std'][0] or 0) * 1.25)
        else:
            names = ['BOD 계획유입수질', 'BOD 유입수질', 'T-N 계획유입수질', 'T-N 유입수질', '강우량']
            src = [('T', 'plan'), ('H', 'inf'), ('W', 'std'), ('K', 'eff')]
            ymax = _nice(max(d.bod.max(), P['plan'][0] or 0) * 1.05)
        lr = []
        for k, t in enumerate(names):
            put(ws, rr, 9 + k, t, 'small'); store[(sname, rr, 9 + k)] = t
            lr.append(f"'{sname}'!${CL(9+k)}${rr}")
        charts.append(dict(kind='line5', sheet=sname, frm=(0, rr), to=(7, rr + 29),
                           lines=[(lr[i], dbr(c), stl) for i, (c, stl) in enumerate(src)], rain=(lr[4], dbr('E')), cat=dbr('AG'),
                           ymax=ymax, shape=[f"일별 {word}수질 BOD·T-N ({years[0]}~{years[-1]})", f'{word}수질', '(mg/L)', '강우량', '(mm/일)']))
        rr += 31
        if not eff:
            # 최근연도 일별 유입·방류수질 (항목별)
            ly = years[-1]
            idx = d.index[d.year == ly]
            a0, a1 = int(idx.min()) + 2, int(idx.max()) + 2
            def dr(c): return f'{DB}!${c}${a0}:${c}${a1}'
            merge(ws, rr, 1, rr, 7, f'[{sec+1}] {ly}년 일별 유입·방류수질 (BOD / TOC / SS / T-N / T-P)', 'band')
            lab4 = ['계획유입수질', '유입수질', '계획방류수질', '방류수질']
            lr4 = []
            for k, t in enumerate(lab4):
                put(ws, rr, 9 + k, t, 'small'); store[(sname, rr, 9 + k)] = t
                lr4.append(f"'{sname}'!${CL(9+k)}${rr}")
            planC, stdC, infC, effC = 'TUVWX', ['Y', 'Z', 'AA', 'AB', 'AC'], 'HIJKL', 'OPQRS'
            for k in range(5):
                tpl = {0: 2, 1: 3, 2: 4}.get(k, 2)
                emax = {3: _nice(max(d[d.year == ly].etn.max(), P['std'][3] or 0) * 1.4),
                        4: _nice(max(d[d.year == ly].etp.max(), P['std'][4] or 0) * 1.6)}.get(k)
                top = rr + 1 + 20 * k
                charts.append(dict(kind='daily', tpl=tpl, sheet=sname, frm=(0, top), to=(7, top + 19), item=ITEMS[k],
                                   names=lr4, cat=dr('AF'), plan=dr(planC[k]), inf=dr(infC[k]), std=dr(stdC[k]), eff=dr(effC[k]),
                                   axis2=emax, title=name))
        ws.column_dimensions['A'].width = 26
        for c in 'BCDEFG': ws.column_dimensions[c].width = 13
        ws.sheet_view.showGridLines = False
    quality('in')
    quality('out')

    # ============================================================ 일별통합데이터
    ws = wb.create_sheet(DB)
    heads = ['날짜', '연도', '월', '계절', '강수량(mm)', '유입량(㎥/일)\n(실제유입량기준)', '강우구분'] + [f'{i}(㎎/L)' for i in ITEMS] + ['시설용량(상수)'] + \
            ['방류량(㎥/일)'] + [f'방류{i}(㎎/L)' for i in ITEMS] + [f'설계{i}' for i in ITEMS] + [f'방류기준{i}' for i in ITEMS] + \
            ['전기간평균유입량', '연도표시', '월표시', '반기표시', '절기']
    for c, h in enumerate(heads, 1): put(ws, 1, c, h, 'hdr')
    ws.row_dimensions[1].height = 30
    fdb = Font(name=AR, size=9)
    def nv(x): return None if pd.isna(x) else float(x)
    for i, row in d.iterrows():
        rr = i + 2
        vals = {1: row.date.to_pydatetime(), 2: int(row.year), 3: int(row.month), 4: row.season, 5: float(row.rain), 6: nv(row.q_in),
                7: (f'=IF(E{rr}>={RTH},"강우시",IF(AND({NIM}>0,MAX(INDEX($E$1:$E${R1},MAX(2,ROW()-{NIM})):E{rr-1})>={RTH}),"강우영향일","청천시"))'
                    if rr > 2 else f'=IF(E{rr}>={RTH},"강우시","청천시")'),
                13: f'={CAP}', 14: nv(row.q_out),
                30: f'=ROUND(AVERAGE($F$2:$F${R1}),0)',
                31: f'=IF(AND(C{rr}=1,DAY(A{rr})=1),RIGHT(B{rr},2)&"-01","")',
                32: f'=IF(DAY(A{rr})=1,C{rr}&"월","")',
                33: f'=IF(AND(DAY(A{rr})=1,OR(C{rr}=1,C{rr}=7)),RIGHT(B{rr},2)&"."&TEXT(C{rr},"00"),"")',
                34: row.jg}
        for k in range(5):
            vals[8 + k] = nv(row[INF[k]]); vals[15 + k] = nv(row['e' + INF[k]])
            vals[20 + k] = f'={PL(k)}'; vals[25 + k] = f'={SD(k)}'
        for c, v in vals.items():
            cell = ws.cell(rr, c, v); cell.font = fdb
        ws.cell(rr, 1).number_format = 'yyyy-mm-dd'
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f'A1:AH{R1}'
    for c, w in zip(range(1, 35), [12, 7, 6, 8, 10, 14, 11] + [10] * 27): ws.column_dimensions[CL(c)].width = w

    # 차트 캐시용 DB 값
    dbv = {'E': d.rain.tolist(), 'F': d.q_in.tolist(), 'G': d.cls.tolist(), 'M': [P['cap']] * N, 'AD': [avg_all] * N,
           'AE': [f'{x:%y}-01' if (x.month == 1 and x.day == 1) else '' for x in d.date], 'AF': d.mlab.tolist(), 'AG': d.half.tolist(), 'AH': d.jg.tolist()}
    for k in range(5):
        dbv['HIJKL'[k]] = d[INF[k]].tolist(); dbv['OPQRS'[k]] = d['e' + INF[k]].tolist()
        dbv['TUVWX'[k]] = [P['plan'][k]] * N; dbv[['Y', 'Z', 'AA', 'AB', 'AC'][k]] = [P['std'][k]] * N

    # ============================================================ 원본 시트
    used = set()
    for y, src in raw_sheets:
        base = f'원본_{y}'[:28]; nm = base; k = 2
        while nm in used:
            nm = f'{base}_{k}'; k += 1
        used.add(nm)
        ws = wb.create_sheet(nm)
        for row in src.iter_rows():
            for c in row:
                if c.value is None and not c.has_style:
                    continue
                t = ws.cell(c.row, c.column, c.value)
                if c.has_style:
                    t.font = copy.copy(c.font); t.border = copy.copy(c.border); t.fill = copy.copy(c.fill)
                    t.number_format = c.number_format; t.alignment = copy.copy(c.alignment)
        for m in src.merged_cells.ranges:
            ws.merge_cells(str(m))
        for k, dmn in src.column_dimensions.items():
            if dmn.width: ws.column_dimensions[k].width = dmn.width
    ws = wb.create_sheet('원본_강수량')
    put(ws, 1, 1, '날짜', 'hdr'); put(ws, 1, 2, '강수량(mm)', 'hdr')
    for i, row in rain_df.sort_values('date').reset_index(drop=True).iterrows():
        ws.cell(i + 2, 1, row.date.to_pydatetime()).number_format = 'yyyy-mm-dd'
        ws.cell(i + 2, 2, None if pd.isna(row.rain) else float(row.rain))
    ws['D1'] = f"자료: 기상청 기상자료개방포털 {P.get('station') or ''} 관측소 일강수량"
    ws.column_dimensions['A'].width = 12

    wb.calculation.fullCalcOnLoad = True
    wb.active = 0
    bio = io.BytesIO()
    wb.save(bio)

    def resolve(ref):
        sh, rng = ref.rsplit('!', 1)
        sh = sh.strip("'"); rng = rng.replace('$', '')
        a, b = (rng.split(':') + [rng])[:2] if ':' in rng else (rng, rng)
        import re
        ca, ra_ = re.match(r'([A-Z]+)(\d+)', a).groups(); cb, rb = re.match(r'([A-Z]+)(\d+)', b).groups()
        ra_, rb = int(ra_), int(rb)
        if sh == DB:
            col = dbv[ca]
            return [None if (isinstance(v, float) and np.isnan(v)) else v for v in col[ra_ - 2: rb - 1]]
        from openpyxl.utils import column_index_from_string as CI
        out = []
        for r_ in range(ra_, rb + 1):
            for c_ in range(CI(ca), CI(cb) + 1):
                out.append(store.get((sh, r_, c_)))
        return out

    return CH.inject(bio.getvalue(), charts, resolve, P)


def _nice(v):
    """축 최대값을 보기 좋은 수로 올림"""
    if not v or v <= 0 or np.isnan(v):
        return 1
    import math
    e = 10 ** math.floor(math.log10(v))
    for m in (1, 1.2, 1.5, 2, 2.5, 3, 4, 5, 6, 7, 8, 9, 10):
        if m * e >= v:
            return round(m * e, 10)
    return 10 * e
