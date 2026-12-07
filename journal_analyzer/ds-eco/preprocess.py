"""
ds-eco 전용 전처리 (더존 Amaranth10 분개장·계정별원장)
(2026-12-07 blue sky 요청)

[분개장]
Amaranth10 분개장은 한 행에 차변 또는 대변 계정 하나만 있고 열 이름이
'승인일/승인번호/차변금액/차변계정과목/대변계정과목/대변금액' 이다. 그대로 두면 공용 엔진이
'차변'·'대변'이 들어간 열을 모두 금액 열로 보고 계정과목 두 열을 지워버려 계정명이 사라진다.

1) 끝의 '합계' 행 제거 (안 지우면 금액 2배)
2) 전표일자 = 승인일, 전표번호 = 승인일+승인번호 (예: 20260101-1) — 승인번호는 날짜마다 1부터 다시 시작
3) 차변계정과목/대변계정과목 → 한 열로 합쳐 '[5110001]복리후생비_4대보험' 분리
   계정명은 **세목** 그대로(예: '복리후생비_4대보험(제)') — task_list가 세목명으로 작성돼 있어 모든
   분석은 세목 기준. 계정별원장은 상위계정(코드 앞 5자리+'00', 예: 5110000 복리후생비) 단위라
   '상위계정코드'/'상위계정명' 열을 따로 두고, 공용 엔진 4번 TB_TO_GL_TEST만 상위계정명으로 합산해
   원장과 대사한다(2026-12-07 blue sky 1번안 결정 — 계정명을 상위로 바꾼 A안은 세목 파라미터가
   엉뚱한 계정에 유사매칭돼 폐기).
   상위계정명은 계정별원장에서 가져오고, 원장에 없는 상위계정(전기에만 있는 계정 등)은
   분개장의 상위코드 행 이름 → 세목명의 '_' 앞부분 → 세목명 그대로 순으로 대신한다.
   제조/판관 같은 이름 구분: 코드 5xxxxxx → '(제)', 8xxxxxx → '(판)' (daeilenc와 같은 표기)
4) 차변금액/대변금액 → 차변/대변, 원래 계정과목 두 열 삭제
5) 검증: 변환 전후 차변·대변 합계 일치, 전표별 차대 균형

[계정별원장]
Amaranth10 원장은 한 시트에 전 계정이 '계정코드/계정명/날짜/적요/거래처코드/거래처명/
사업자(주민)번호/차변/대변/잔액' 으로 나열된다. 엔진은 이 형식을 모르므로(시트 전체를 계정 1개로 읽음)
'{원본명}_변환.xlsx' 로 계정 1개 = 시트 1개(공용 더존 8열 형식)로 나눈다. 시트명은 분개장과 같은
'{순번}_{계정명}({코드})'. 원본·이 파일이 안 바뀌면 재생성 안 함.
"""
import os
import re

import openpyxl
import pandas as pd

_DIR = os.path.dirname(os.path.abspath(__file__))
_LEDGER_DIRS = [os.path.join(_DIR, 'data', 'current'), os.path.join(_DIR, 'data', 'previous')]
_TAG = '[ds-eco/preprocess]'
_SRC = ['승인일', '승인번호', '차변금액', '차변계정과목', '대변계정과목', '대변금액']
_ACCT_RE = r'^\s*\[(\d+)\]\s*(.*?)\s*$'
_LEDGER_COLS = ['계정코드', '계정명', '날짜', '적요', '거래처코드', '거래처명', '사업자(주민)번호',
                '차변', '대변', '잔액']
_LEDGER_OUT_HEADER = ['날짜', '적요란', '코드', '거래처명', '사업자등록번호', '차변', '대변', '잔액']


def _amount(s: pd.Series) -> pd.Series:
    s = s.astype(str).str.replace(',', '', regex=False).str.replace('원', '', regex=False).str.strip()
    return pd.to_numeric(s, errors='coerce').fillna(0)


def _suffix(code: str) -> str:
    return {'5': '(제)', '8': '(판)'}.get(str(code)[:1], '')


def _clean_name(name) -> str:
    """'장 기 금 융 상 품' 처럼 원장 계정명에 낀 공백 제거."""
    return re.sub(r'\s+', '', str(name)) if name is not None and not pd.isna(name) else ''


# ── 계정별원장 ─────────────────────────────────────────────────────────────────
def _ledger_sources() -> list:
    """단일 시트 Amaranth10 원장(.xlsx, 머리글 '계정코드/계정명')만 고른다. 변환본·구형 .xls 제외."""
    out = []
    for d in _LEDGER_DIRS:
        if not os.path.isdir(d):
            continue
        for f in sorted(os.listdir(d)):
            if ('계정별원장' not in f or not f.endswith('.xlsx') or f.startswith('~$')
                    or f.endswith('_변환.xlsx')):
                continue
            p = os.path.join(d, f)
            try:
                wb = openpyxl.load_workbook(p, read_only=True)
                hdr = next(wb.worksheets[0].iter_rows(min_row=1, max_row=1, values_only=True), ())
                one = len(wb.sheetnames) == 1
                wb.close()
            except Exception:
                continue
            if one and [str(h).strip() if h else '' for h in hdr[:2]] == ['계정코드', '계정명']:
                out.append(p)
    return out


def _read_ledger(src: str) -> pd.DataFrame:
    L = pd.read_excel(src, dtype={'계정코드': str, '거래처코드': str})
    L.columns = [str(c).strip() for c in L.columns]
    missing = [c for c in _LEDGER_COLS if c not in L.columns]
    if missing:
        raise ValueError(f'{_TAG} 계정별원장 열 없음: {missing} — {os.path.basename(src)}')
    L['계정코드'] = L['계정코드'].astype(str).str.strip()
    return L


def _ledger_parent_names() -> dict:
    """원장 {상위계정코드: 계정명(공백 제거)}."""
    names = {}
    for src in _ledger_sources():
        L = _read_ledger(src)
        for c, n in L.dropna(subset=['계정명'])[['계정코드', '계정명']].drop_duplicates('계정코드').values:
            names.setdefault(c, _clean_name(n))
    return names


def _num(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, str):
        v = v.replace(',', '').strip()
        if not v:
            return None
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def _convert_ledger(src: str) -> None:
    out_path = src[:-5] + '_변환.xlsx'
    if os.path.isfile(out_path) and os.path.getmtime(out_path) >= max(os.path.getmtime(src),
                                                                     os.path.getmtime(__file__)):
        return
    L = _read_ledger(src)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    total_dr = total_cr = 0.0
    n = 0
    for idx, (code, g) in enumerate(L.groupby('계정코드', sort=False)):
        name = _clean_name(g['계정명'].dropna().iloc[0]) if g['계정명'].notna().any() else code
        title_name = re.sub(r'[\\/*?:\[\]]', ' ', name + _suffix(code))
        suffix = f'({code})'
        room = 31 - len(str(idx)) - 1 - len(suffix)
        ws = wb.create_sheet(f'{idx}_{title_name[:room]}{suffix}')
        ws.append(_LEDGER_OUT_HEADER)
        n += 1
        for r in g.itertuples(index=False):
            vals = dict(zip(g.columns, r))
            dr, cr, bal = _num(vals['차변']), _num(vals['대변']), _num(vals['잔액'])
            date = vals['날짜']
            date = None if date is None or (isinstance(date, float) and pd.isna(date)) else str(date)[:10]
            desc = vals['적요'] if isinstance(vals['적요'], str) else None
            ws.append([date, desc,
                       None if pd.isna(vals['거래처코드']) else vals['거래처코드'],
                       None if pd.isna(vals['거래처명']) else vals['거래처명'],
                       None if pd.isna(vals['사업자(주민)번호']) else vals['사업자(주민)번호'],
                       dr, cr, bal])
            t = re.sub(r'[\s\[\]]', '', desc or '')
            if date and t not in ('전기이월', '월계', '누계'):
                total_dr += dr or 0
                total_cr += cr or 0
    wb.save(out_path)
    print(f'  {_TAG} 계정별원장 변환: {os.path.basename(src)} → {os.path.basename(out_path)} '
          f'({n}개 계정, 원장 거래 차변 {total_dr:,.0f} / 대변 {total_cr:,.0f})')


# ── 분개장 ───────────────────────────────────────────────────────────────────
def preprocess(df: pd.DataFrame) -> pd.DataFrame:
    d = df.copy()
    d.columns = [str(c).strip() for c in d.columns]
    if not all(c in d.columns for c in _SRC):
        print(f'  {_TAG} Amaranth10 분개장 열이 없음 → 변환 건너뜀')
        return df

    # 1) 합계·빈 행 제거
    is_total = d['승인일'].astype(str).str.replace(' ', '').isin(['합계', '총계', '누계', '월계'])
    no_acct = d['차변계정과목'].isna() & d['대변계정과목'].isna()
    drop = is_total | no_acct
    if drop.any():
        print(f'  {_TAG} 합계/계정없는 행 {int(drop.sum())}건 제거')
    d = d[~drop].copy()

    dr, cr = _amount(d['차변금액']), _amount(d['대변금액'])
    src_dr, src_cr = dr.sum(), cr.sum()

    # 2) 전표일자·전표번호
    date = pd.to_datetime(d['승인일'], errors='coerce')
    if date.isna().any():
        raise ValueError(f'{_TAG} 승인일을 날짜로 못 읽은 행 {int(date.isna().sum())}건')
    no = pd.to_numeric(d['승인번호'], errors='coerce')
    no_str = no.astype('Int64').astype(str).where(no.notna(), d['승인번호'].astype(str).str.strip())
    d['전표일자'] = date.dt.strftime('%Y-%m-%d')   # 문자열로: datetime이면 공용 전처리가 숫자로 보고 YYYYMMDD 파싱 → NaT
    d['전표번호'] = date.dt.strftime('%Y%m%d') + '-' + no_str

    # 3) 계정 합치기·분리 → 상위계정 기준 계정명 + 세목
    both = d['차변계정과목'].notna() & d['대변계정과목'].notna()
    if both.any():
        raise ValueError(f'{_TAG} 차변·대변 계정이 모두 있는 행 {int(both.sum())}건 — 형식 확인 필요')
    acct = d['차변계정과목'].fillna(d['대변계정과목']).astype(str)
    parts = acct.str.extract(_ACCT_RE)
    bad = parts[0].isna()
    if bad.any():
        print(f'  {_TAG} [경고] [코드]계정명 형식이 아닌 계정 {int(bad.sum())}건: {acct[bad].unique()[:5].tolist()}')
    sub_code = parts[0].fillna('')
    sub_name = parts[1].where(~bad, acct.str.strip()).fillna('')
    parent = sub_code.where(sub_code.str.len() < 7, sub_code.str[:5] + '00')

    ledger_names = _ledger_parent_names()
    own = {c: _clean_name(n) for c, n in zip(sub_code, sub_name) if c.endswith('00')}
    fallback_used = {}

    def _parent_name(pc: str, sc: str, sn: str) -> str:
        if pc in ledger_names:
            return ledger_names[pc]
        if pc in own:
            return own[pc]
        nm = _clean_name(sn.split('_')[0]) if sc != pc else _clean_name(sn)
        fallback_used[pc] = nm
        return nm

    pairs = pd.DataFrame({'p': parent, 's': sub_code, 'n': sub_name}).drop_duplicates()
    pmap = {(p, s): _parent_name(p, s, n) for p, s, n in pairs.values}
    pname = pd.Series([pmap[(p, s)] for p, s in zip(parent, sub_code)], index=d.index)
    if not ledger_names:
        print(f'  {_TAG} [경고] 계정별원장 없음 → 상위계정명을 분개장 세목명에서 추정')
    elif fallback_used:
        print(f'  {_TAG} 원장에 없는 상위계정 {len(fallback_used)}개는 세목명으로 대신: '
              f'{sorted(fallback_used.items())[:10]}')

    d['계정과목코드'] = sub_code
    d['계정명'] = sub_name + sub_code.map(_suffix)
    d['상위계정코드'] = parent
    d['상위계정명'] = pname + parent.map(_suffix)

    # 4) 금액 열
    d['차변'], d['대변'] = dr, cr
    d = d.drop(columns=_SRC)
    lead = ['전표일자', '전표번호', '계정과목코드', '계정명', '상위계정코드', '상위계정명', '차변', '대변']
    d = d[lead + [c for c in d.columns if c not in lead]]

    # 5) 검증
    if abs(d['차변'].sum() - src_dr) > 0.5 or abs(d['대변'].sum() - src_cr) > 0.5:
        raise ValueError(f'{_TAG} 변환 전후 합계 불일치')
    key = d['구분'].astype(str) + '|' + d['전표번호'] if '구분' in d.columns else d['전표번호']
    g = d.groupby(key)[['차변', '대변']].sum()
    unbal = (g['차변'] - g['대변']).abs() > 0.5
    print(f'  {_TAG} {len(d):,}행, 전표 {len(g):,}건, 계정 {d["계정명"].nunique()}개'
          f'(상위계정 {d["상위계정명"].nunique()}개) — 차변 {src_dr:,.0f} / 대변 {src_cr:,.0f}, '
          f'차대 불일치 전표 {int(unbal.sum())}건')
    if unbal.any():
        print(f'  {_TAG} [경고] 불일치 전표 예: {g[unbal].head(5).index.tolist()}')

    # 6) 계정별원장 변환 + 당기 분개장(상위계정)과 계정별 대사
    for src in _ledger_sources():
        _convert_ledger(src)
        _reconcile_ledger(src, d)
    return d


def _reconcile_ledger(src: str, d: pd.DataFrame) -> None:
    """원장 거래(전기이월·월계·누계 제외) 계정별 차변·대변 합계 vs 같은 기간 분개장 상위계정 합계."""
    L = _read_ledger(src)
    t = L['적요'].astype(str).str.replace(r'[\s\[\]]', '', regex=True)
    txn = L[L['날짜'].notna() & ~t.isin(['전기이월', '월계', '누계'])].copy()
    if txn.empty:
        return
    for c in ('차변', '대변'):
        txn[c] = _amount(txn[c].fillna(''))
    dates = pd.to_datetime(txn['날짜'], errors='coerce')
    jd = pd.to_datetime(d['전표일자'], errors='coerce')
    j = d[(jd >= dates.min()) & (jd <= dates.max())]
    if '구분' in j.columns:
        j = j[j['구분'] == ('전기' if os.sep + 'previous' + os.sep in src else '당기')]
    m = (txn.groupby('계정코드')[['차변', '대변']].sum()
         .join(j.groupby('상위계정코드')[['차변', '대변']].sum(), lsuffix='_원장', rsuffix='_분개장', how='outer')
         .fillna(0))
    bad = m[((m['차변_원장'] - m['차변_분개장']).abs() > 0.5) | ((m['대변_원장'] - m['대변_분개장']).abs() > 0.5)]
    print(f'  {_TAG} 원장↔분개장 계정별 대사({dates.min():%Y-%m-%d}~{dates.max():%Y-%m-%d}): '
          f'{len(m)}개 계정 중 불일치 {len(bad)}개')
    if len(bad):
        print(f'  {_TAG} [경고] 불일치 계정: {bad.head(10).to_dict("index")}')
