"""원본 자료 읽기
- 운영현황: 하수도정보시스템 '유량및수질관리' 연도별 엑셀(.xlsx) — 연도마다 열 구성이 달라도 헤더 글자로 찾음
- 강수량: 기상청 기상자료개방포털 일자료(.xls 텍스트/.csv/.xlsx)
"""
import io
import re
import numpy as np
import pandas as pd
import openpyxl

QUALITY_KEYS = [('BOD', 'bod'), ('COD', 'cod'), ('TOC', 'toc'), ('SS', 'ss'), ('T-N', 'tn'), ('T-P', 'tp'), ('총대장균군', 'ec')]


def _num(v):
    if v is None:
        return np.nan
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace(',', '').strip()
    if s in ('', '-'):
        return np.nan
    try:
        return float(s)
    except ValueError:
        return np.nan


def _norm(s):
    return re.sub(r'\s+', '', str(s or ''))


def read_operation(file, name=''):
    """운영현황 엑셀 1개 → [(DataFrame, Worksheet, 처리장명, 시트명), ...]
    한 파일 안에 연도별 시트가 여러 개여도 '날짜' 머리글이 있는 시트를 모두 읽는다."""
    data = file.read() if hasattr(file, 'read') else open(file, 'rb').read()
    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    out, skipped = [], []
    for ws in wb.worksheets:
        try:
            res = _parse_op_sheet(ws, f'{name} [{ws.title}]')
        except ValueError as e:
            skipped.append(str(e))
            continue
        if res is None:
            continue
        df, plant = res
        if not df.empty:
            out.append((df, ws, plant, ws.title))
    if not out:
        raise ValueError(f'{name}: 운영현황 자료가 있는 시트를 찾지 못했습니다. ' + ' / '.join(skipped[:3]))
    return out


def _parse_op_sheet(ws, name):
    """시트 1개 해석. '날짜' 머리글이 없으면 None (자료 시트가 아님)"""
    title = str(ws.cell(1, 1).value or '')
    hdr = None
    for r in range(1, 8):
        if any(_norm(ws.cell(r, c).value).startswith('날짜') for c in range(1, min(ws.max_column, 6) + 1)):
            hdr = r
            break
    if hdr is None:
        return None
    sub = hdr + 1
    group, cur = {}, ''
    for c in range(1, ws.max_column + 1):
        g = ws.cell(hdr, c).value
        if g not in (None, ''):
            cur = _norm(g)
        group[c] = cur
    cols = {}
    for c in range(1, ws.max_column + 1):
        g = group[c]
        h = _norm(ws.cell(sub, c).value or ws.cell(hdr, c).value)
        if g.startswith('날짜') and 'date' not in cols:
            cols['date'] = c
        elif g.startswith('실제유입량'):
            cols['q_in'] = c
        elif g.startswith('유입량') and 'q_in_total' not in cols:
            cols['q_in_total'] = c
        elif g.startswith('방류량'):
            cols['q_out'] = c
        elif g.startswith('기상청'):
            cols['rain_site'] = c
        elif g in ('유입수질(연계전)', '방류수질'):
            pre = '' if g.startswith('유입') else 'e'
            if '수시로' in h:
                continue
            for key, k in QUALITY_KEYS:
                if h.startswith(key) and pre + k not in cols:
                    cols[pre + k] = c
    if 'q_in' not in cols:
        cols['q_in'] = cols.get('q_in_total')
    if not cols.get('q_in') or not cols.get('date'):
        raise ValueError(f'{name}: 유입량 또는 날짜 열을 찾지 못했습니다.')
    rows = []
    for r in range(sub + 1, ws.max_row + 1):
        d = ws.cell(r, cols['date']).value
        if isinstance(d, str):
            try:
                d = pd.Timestamp(d.strip())
            except Exception:
                continue
        if not hasattr(d, 'year'):
            continue
        rec = {'date': pd.Timestamp(d).normalize()}
        for k, c in cols.items():
            if k not in ('date', 'q_in_total') and c:
                rec[k] = _num(ws.cell(r, c).value)
        rows.append(rec)
    df = pd.DataFrame(rows)
    plant = ''
    t = title.replace('유량및수질관리', '').strip()
    mm = re.search(r'(.*공공하수처리시설)', t)
    if mm:
        plant = mm.group(1).strip()
    return df, plant


def read_rain(file, name=''):
    """강수량 파일 → DataFrame(date, rain), 관측소명"""
    data = file.read() if hasattr(file, 'read') else open(file, 'rb').read()
    station = ''
    # 1) 기상자료개방포털 텍스트(.xls 확장자의 탭 구분 텍스트)
    if not data[:4] in (b'PK\x03\x04', b'\xd0\xcf\x11\xe0'):
        txt = None
        for enc in ('cp949', 'utf-8-sig', 'utf-8'):
            try:
                txt = data.decode(enc)
                break
            except UnicodeDecodeError:
                pass
        if txt is not None:
            sep = '\t' if txt.count('\t') > txt.count(',') else ','
            recs = []
            for line in txt.replace('\r', '').split('\n'):
                p = [x.strip() for x in line.split(sep)]
                if len(p) >= 4 and p[0].isdigit() and re.match(r'\d{4}-\d{2}-\d{2}', p[2]):
                    recs.append((pd.Timestamp(p[2]), _num(p[3])))
                    station = station or p[1]
            if recs:
                return pd.DataFrame(recs, columns=['date', 'rain']), station
            df = pd.read_csv(io.StringIO(txt), sep=sep)
            return _rain_from_table(df), station
    # 2) 엑셀 — 모든 시트를 읽어 합친다
    sheets = pd.read_excel(io.BytesIO(data), header=None, sheet_name=None)
    parts = []
    for sname, df in sheets.items():
        found = False
        for r in range(min(20, len(df))):
            row = [str(x) for x in df.iloc[r].tolist()]
            if any(('일시' in x) or ('날짜' in x) for x in row) and any('강수' in x for x in row):
                df.columns = row
                df = df.iloc[r + 1:]
                found = True
                break
        if not found:
            continue
        if not station and '지점명' in df.columns and df['지점명'].notna().any():
            station = str(df['지점명'].dropna().iloc[0])
        try:
            parts.append(_rain_from_table(df))
        except StopIteration:
            continue
    if not parts:
        raise ValueError(f'{name}: 강수량 자료(일시·강수량 열)를 찾지 못했습니다.')
    return pd.concat(parts, ignore_index=True), station


def _rain_from_table(df):
    dcol = next(c for c in df.columns if ('일시' in str(c)) or ('날짜' in str(c)) or (str(c).lower() == 'date'))
    rcol = next(c for c in df.columns if '강수' in str(c) and '시각' not in str(c) and '1시간' not in str(c))
    out = pd.DataFrame({'date': pd.to_datetime(df[dcol], errors='coerce'), 'rain': df[rcol].map(_num)})
    return out.dropna(subset=['date'])


def combine(op_frames, rain_df, toc_factor=0.625):
    """연도별 운영자료 + 강수량 → 통합 일자료"""
    df = pd.concat(op_frames, ignore_index=True)
    df = df.dropna(subset=['date']).drop_duplicates('date', keep='last').sort_values('date')
    full = pd.DataFrame({'date': pd.date_range(df.date.min(), df.date.max(), freq='D')})
    df = full.merge(df, on='date', how='left')
    # 여러 파일·시트에 같은 날짜가 겹치면 합산하지 않고 첫 유효값 사용
    rain = (rain_df.dropna(subset=['date']).assign(date=lambda x: pd.to_datetime(x['date']).dt.normalize())
            .groupby('date', as_index=False)['rain'].first())
    df = df.merge(rain, on='date', how='left')
    for c in ['q_in', 'q_out', 'bod', 'cod', 'toc', 'ss', 'tn', 'tp', 'ec', 'ebod', 'ecod', 'etoc', 'ess', 'etn', 'etp', 'eec']:
        if c not in df:
            df[c] = np.nan
    # TOC 미측정일은 COD × 환산계수
    df['toc_conv'] = df['toc'].isna() & df['cod'].notna()
    df['toc'] = df['toc'].fillna(df['cod'] * toc_factor)
    df['etoc'] = df['etoc'].fillna(df['ecod'] * toc_factor)
    df['rain'] = df['rain'].fillna(0.0)
    return df.reset_index(drop=True)
