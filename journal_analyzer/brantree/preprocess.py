# -*- coding: utf-8 -*-
"""
journal_analyzer/brantree/preprocess.py
=======================================
brantree 분개장 전용 전처리 (2026-12-21 blue sky 요청).

호출 시점: main_analyzer.py 의 load_data() 직후, 공통 표준 전처리(_preprocess_df) 이전.

문제
----
원본 CSV(당기_BRANTREE_분개장25년.csv) 마지막 행이 합계 행이다
(전표번호='합계', 전표일자 없음, 차변·대변 각 75,789,745,494원). 전처리가 없어
이 행이 분개장에 그대로 들어가 차·대변 합계가 부풀려지고 있었다(JET 앱 1단계 검증에서 발견).

처리
----
전표번호가 '합계'·'소계'·'총계'인 행을 제거하고, 제거 전후 차·대변 합계를 출력한다.
"""
import os

import pandas as pd

_TOTAL_WORDS = {'합계', '소계', '총계', '총합계'}


def _ledger_parent_names() -> dict:
    """data/current 계정별원장의 {계정코드: '[코드]계정명'}. 원장이 없으면 빈 dict."""
    cur = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'data', 'current')
    if not os.path.isdir(cur):
        return {}
    out = {}
    for f in sorted(os.listdir(cur)):
        if '계정별원장' not in f or not f.endswith('.xlsx') or f.startswith('~$'):
            continue
        led = pd.read_excel(os.path.join(cur, f), usecols=['계정코드', '계정명'], dtype=str)
        for code, name in led.dropna().drop_duplicates('계정코드').itertuples(index=False):
            out[code.strip()] = f'[{code.strip()}]{name.strip()}'
    return out


def _add_tb_parent(df: pd.DataFrame) -> pd.DataFrame:
    """분개장 세목 '[10301]보통예금'을 원장 상위계정 '[10300]보통예금'으로 묶는 상위계정명 열.

    계정별원장은 상위계정(끝 두 자리 00) 단위, 분개장은 세목 단위라 4번 TB_TO_GL_TEST에서
    13개 계정이 매칭되지 않았다(2026-12-22). 공용 엔진은 상위계정명 열이 있으면 TB 대사만
    이 이름으로 합산한다(ds-eco와 같은 방식). 세목 코드가 아니거나 원장에 상위계정이 없으면 빈칸.
    """
    acct_col = '계정과목' if '계정과목' in df.columns else ('계정명' if '계정명' in df.columns else None)
    parents = _ledger_parent_names()
    if acct_col is None or not parents:
        return df
    code = df[acct_col].astype(str).str.extract(r'^\[(\d{5})\]', expand=False)
    pcode = code.str[:3] + '00'
    parent = pcode.map(parents)
    parent = parent.where((code != pcode) & parent.notna(), '')
    df = df.copy()
    df['상위계정명'] = parent.fillna('')
    sub = df.loc[df['상위계정명'] != '', [acct_col, '상위계정명']].drop_duplicates()
    if not sub.empty:
        print(f'  [brantree 전처리] 세목 {len(sub)}개 → 상위계정명 지정 (TB 대사용): '
              + ', '.join(f'{a}→{p}' for a, p in sub.itertuples(index=False)))
    return df


def _align_current_columns(df: pd.DataFrame) -> pd.DataFrame:
    """26년 당기 분개장(.xls 내려받기) 열 이름을 전기 CSV 형식에 맞춘다 (2026-12-22).

    당기: 일자/전표번호/구분/계정과목/차변/대변/적요/코드(거래처)/거래처명/번호/코드/PJT명
    전기: 전표번호/계정과목/차변/대변/적요/거래처코드/거래처명/전표일자/번호/코드
    그대로 합치면 '일자'와 '전표일자'가 따로 생겨 당기 행의 전표일자가 비고,
    월별·총계정원장 등 날짜 기준 분석이 당기를 0건으로 처리했다.
    """
    if '일자' not in df.columns:
        return df
    df = df.copy()
    cur = df['일자'].notna()
    if '전표일자' not in df.columns:
        df['전표일자'] = None
    df.loc[cur, '전표일자'] = df.loc[cur, '일자']
    if '코드' in df.columns:                    # 당기 첫 번째 '코드' = 거래처코드
        if '거래처코드' not in df.columns:
            df['거래처코드'] = None
        df.loc[cur, '거래처코드'] = df.loc[cur, '코드']
        df.loc[cur, '코드'] = df.loc[cur, '코드.1'] if '코드.1' in df.columns else None
    df = df.drop(columns=[c for c in ('일자', '코드.1') if c in df.columns])
    print(f'  [brantree 전처리] 당기 열 이름 정렬: 일자→전표일자, 코드→거래처코드 ({int(cur.sum()):,}행)')
    return df


def preprocess(df: pd.DataFrame) -> pd.DataFrame:
    return _add_tb_parent(_drop_total_rows(_align_current_columns(df)))


def _drop_total_rows(df: pd.DataFrame) -> pd.DataFrame:
    if '전표번호' not in df.columns:
        return df
    no = df['전표번호'].astype(str).str.replace(r'\s+', '', regex=True)
    total = no.isin(_TOTAL_WORDS)
    if not total.any():
        return df
    out = df[~total].reset_index(drop=True)
    num = lambda s: pd.to_numeric(s.astype(str).str.replace(r'[,\s]', '', regex=True),  # noqa: E731 — 원본 금액은 '98,974,726' 문자열
                                  errors='coerce').fillna(0).sum()
    dr, cr = num(out['차변']), num(out['대변'])
    print(f'  [brantree 전처리] 합계행 {int(total.sum())}건 제거 '
          f'(차변 {num(df.loc[total, "차변"]):,.0f}) → {len(out):,}행 / 차변 {dr:,.0f} / 대변 {cr:,.0f}'
          + ('' if abs(dr - cr) < 1 else '  ⚠️ 차대 불일치'))
    return out
