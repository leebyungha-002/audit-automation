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
import pandas as pd

_TOTAL_WORDS = {'합계', '소계', '총계', '총합계'}


def preprocess(df: pd.DataFrame) -> pd.DataFrame:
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
