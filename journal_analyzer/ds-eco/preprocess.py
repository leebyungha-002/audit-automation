"""
ds-eco 전용 전처리 (더존 Amaranth10 분개장)
(2026-12-07 blue sky 요청)

Amaranth10 분개장은 한 행에 차변 또는 대변 계정 하나만 있고 열 이름이
'승인일/승인번호/차변금액/차변계정과목/대변계정과목/대변금액' 이다. 그대로 두면 공용 엔진이
'차변'·'대변'이 들어간 열을 모두 금액 열로 보고 계정과목 두 열을 지워버려 계정명이 사라진다.

1) 끝의 '합계' 행 제거 (안 지우면 금액 2배)
2) 전표일자 = 승인일, 전표번호 = 승인일+승인번호 (예: 20260101-1) — 승인번호는 날짜마다 1부터 다시 시작
3) 차변계정과목/대변계정과목 → 계정과목코드 + 계정명 한 열로 합침 ('[8180000]감가상각비' 분리)
   제조/판관 같은 이름 구분: 코드 5xxxxxx → '(제)', 8xxxxxx → '(판)' (daeilenc와 같은 표기)
4) 차변금액/대변금액 → 차변/대변, 원래 계정과목 두 열 삭제
5) 검증: 변환 전후 차변·대변 합계 일치, 전표별 차대 균형
"""
import pandas as pd

_TAG = '[ds-eco/preprocess]'
_SRC = ['승인일', '승인번호', '차변금액', '차변계정과목', '대변계정과목', '대변금액']
_ACCT_RE = r'^\s*\[(\d+)\]\s*(.*?)\s*$'


def _amount(s: pd.Series) -> pd.Series:
    s = s.astype(str).str.replace(',', '', regex=False).str.replace('원', '', regex=False).str.strip()
    return pd.to_numeric(s, errors='coerce').fillna(0)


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

    # 3) 계정 합치기·분리
    both = d['차변계정과목'].notna() & d['대변계정과목'].notna()
    if both.any():
        raise ValueError(f'{_TAG} 차변·대변 계정이 모두 있는 행 {int(both.sum())}건 — 형식 확인 필요')
    acct = d['차변계정과목'].fillna(d['대변계정과목']).astype(str)
    parts = acct.str.extract(_ACCT_RE)
    bad = parts[0].isna()
    if bad.any():
        print(f'  {_TAG} [경고] [코드]계정명 형식이 아닌 계정 {int(bad.sum())}건: {acct[bad].unique()[:5].tolist()}')
    code = parts[0].fillna('')
    name = parts[1].where(~bad, acct.str.strip())
    suffix = code.str[0].map({'5': '(제)', '8': '(판)'}).fillna('')
    d['계정과목코드'] = code
    d['계정명'] = name + suffix

    # 4) 금액 열
    d['차변'], d['대변'] = dr, cr
    d = d.drop(columns=_SRC)
    lead = ['전표일자', '전표번호', '계정과목코드', '계정명', '차변', '대변']
    d = d[lead + [c for c in d.columns if c not in lead]]

    # 5) 검증
    if abs(d['차변'].sum() - src_dr) > 0.5 or abs(d['대변'].sum() - src_cr) > 0.5:
        raise ValueError(f'{_TAG} 변환 전후 합계 불일치')
    key = d['구분'].astype(str) + '|' + d['전표번호'] if '구분' in d.columns else d['전표번호']
    g = d.groupby(key)[['차변', '대변']].sum()
    unbal = (g['차변'] - g['대변']).abs() > 0.5
    print(f'  {_TAG} {len(d):,}행, 전표 {len(g):,}건, 계정 {d["계정명"].nunique()}개 — '
          f'차변 {src_dr:,.0f} / 대변 {src_cr:,.0f}, 차대 불일치 전표 {int(unbal.sum())}건')
    if unbal.any():
        print(f'  {_TAG} [경고] 불일치 전표 예: {g[unbal].head(5).index.tolist()}')
    return d
