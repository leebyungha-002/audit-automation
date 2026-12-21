# -*- coding: utf-8 -*-
"""0단계 데이터 검증 — 전표별 차대 일치, 전표번호 결번, 분개장 기간·결산일.

원장 대사·원장 잔액 연속성은 범위에서 제외했다(회사별 원장 형식 차이, 2026-12-21 결정).
오류가 있어도 중단하지 않고 '경고'로 표시한다.
"""


import pandas as pd

TOL = 0.5   # 원 단위 반올림 허용


def check_balance(lines: pd.DataFrame) -> pd.DataFrame:
    """차대가 맞지 않는 전표 목록."""
    g = lines.groupby('voucher_key').agg(일자=('date', 'min'), 전표번호=('voucher_no', 'first'),
                                         차변합계=('debit', 'sum'), 대변합계=('credit', 'sum'))
    g['차이'] = g['차변합계'] - g['대변합계']
    bad = g[g['차이'].abs() > TOL].reset_index().rename(columns={'voucher_key': '전표키'})
    return bad


def _sequence(lines: pd.DataFrame) -> pd.Series:
    """전표번호에서 일자 내 순번을 뽑는다. 예: 20260101-12 → 12, 2025010112 → 12, '37' → 37."""
    v = lines.drop_duplicates('voucher_key')[['voucher_key', 'date', 'voucher_no']].copy()
    ymd = v['date'].dt.strftime('%Y%m%d')
    no = v['voucher_no'].str.replace(r'\.0$', '', regex=True)
    m = no.str.extract(r'^(\d{8})[-_/]?(\d+)$')
    dated = pd.to_numeric(m[1].where(m[0] == ymd), errors='coerce')
    plain = pd.to_numeric(no.where(no.str.fullmatch(r'\d{1,7}')), errors='coerce')
    v['seq'] = dated.fillna(plain)
    return v


def check_gaps(lines: pd.DataFrame) -> tuple:
    """(결번 목록 DataFrame, 판정 문구). 번호가 매일 1부터 다시 시작하면 일자별로, 아니면 전체로 본다."""
    v = _sequence(lines)
    rate = v['seq'].notna().mean() if len(v) else 0
    if rate < 0.9:
        return pd.DataFrame(), f'판단 불가 — 전표번호에서 순번을 읽을 수 있는 전표가 {rate:.0%}'
    v = v.dropna(subset=['seq'])
    v['seq'] = v['seq'].astype(int)
    by_day = v.groupby('date')['seq']
    daily = (by_day.min() == 1).mean() >= 0.8
    rows = []
    if daily:
        for d, s in by_day:
            have = set(s)
            for k in sorted(set(range(1, max(have) + 1)) - have):
                rows.append({'일자': d, '결번': k})
        how = '일자별(번호가 매일 1부터 시작)'
    else:
        have = set(v['seq'])
        for k in sorted(set(range(min(have), max(have) + 1)) - have):
            rows.append({'일자': None, '결번': k})
        how = '기간 전체(연속 번호)'
    return pd.DataFrame(rows), how


def period_info(lines: pd.DataFrame) -> dict:
    start, end = lines['date'].min(), lines['date'].max()
    period_end = end + pd.offsets.MonthEnd(0)
    months = lines['date'].dt.to_period('M').nunique()
    return {'시작일': start, '종료일': end, '결산일(자동)': period_end, '포함 월 수': months,
            '중간감사 여부': '예' if months < 12 or period_end.month != 12 else '아니오'}


def run_checks(lines: pd.DataFrame) -> dict:
    bal = check_balance(lines)
    gaps, how = check_gaps(lines)
    per = period_info(lines)
    summary = [
        {'항목': '전표별 차대 일치', '상태': '경고' if len(bal) else '정상',
         '내용': f'불일치 전표 {len(bal):,}개' if len(bal) else f'전표 {lines["voucher_key"].nunique():,}개 모두 일치'},
        {'항목': '전표번호 결번', '상태': '확인' if how.startswith('판단 불가') else ('경고' if len(gaps) else '정상'),
         '내용': how if how.startswith('판단 불가') else f'{how} 결번 {len(gaps):,}개'},
        {'항목': '분개장 기간', '상태': '정보',
         '내용': f'{per["시작일"]:%Y-%m-%d} ~ {per["종료일"]:%Y-%m-%d} ({per["포함 월 수"]}개월), '
                 f'결산일 자동 설정 {per["결산일(자동)"]:%Y-%m-%d}, 중간감사 {per["중간감사 여부"]}'},
        {'항목': '원장 대사·잔액 연속성', '상태': '제외', '내용': '범위 제외(회사별 원장 형식 차이) — 별도 절차로 확인'},
    ]
    return {'summary': pd.DataFrame(summary), 'unbalanced': bal, 'gaps': gaps, 'period': per}
