# -*- coding: utf-8 -*-
"""기존 journal_analyzer 엔진으로 분개장을 불러오는 연결부.

엔진(main_analyzer.main)과 같은 순서로 부른다:
  ① convert_journal.py (회사폴더에 있으면) → ② load_data(data/current·previous)
  → ③ 회사별 preprocess.py → ④ 공통 표준 전처리(_preprocess_df)
엔진 코드와 회사 py는 고치지 않고 불러오기만 한다. 엔진이 원래 만드는 부산물
(data/cache parquet, 일부 회사의 원장 '_변환.xlsx')은 엔진 동작 그대로 생길 수 있다.
"""
import contextlib
import io
import os
import sys

import pandas as pd

from jet import config


class LoadError(Exception):
    pass


def _engine(root: str):
    if root not in sys.path:
        sys.path.insert(0, root)
    import main_analyzer  # noqa: E402 — 엔진 루트를 경로에 넣은 뒤 불러온다
    return main_analyzer


def load_company(company: str, root: str = None) -> tuple:
    """(당기 분개장 DataFrame, 엔진 로그 문자열). 전기 행은 제외한다."""
    root = root or config.ENGINE_ROOT
    comp_dir = os.path.join(root, company)
    if not os.path.isdir(comp_dir):
        raise LoadError(f'회사폴더가 없습니다: {comp_dir}')
    eng = _engine(config.ENGINE_ROOT)   # 엔진은 항상 journal_analyzer 것. root는 회사폴더 위치만 바꾼다(합성 자료 등)
    log = io.StringIO()
    with contextlib.redirect_stdout(log):
        eng._run_company_converter(company)
        df = eng.load_data(comp_dir)
        if df is None or df.empty:
            raise LoadError(f'{company}: data/current 또는 data/previous에 분개장이 없습니다')
        df = eng._apply_company_preprocess(df, company)
        df = eng._preprocess_df(df)
    gubun = eng._get_gubun_col(df)
    if gubun:
        df = df[df[gubun].astype(str).str.strip() == '당기']
    if df.empty:
        raise LoadError(f'{company}: 당기(data/current) 분개장 행이 없습니다')
    df = df.reset_index(drop=True)
    meta = {
        'date_col': eng.COL_DATE, 'no_col': eng.COL_JOURNAL_ID, 'key_col': eng.COL_JOURNAL_KEY,
        'acct_col': eng.COL_ACCOUNT, 'vendor_col': eng.COL_CLIENT, 'memo_col': eng.COL_DESC,
        'debit_col': eng.COL_DEBIT, 'credit_col': eng.COL_CREDIT,
    }
    return df, meta, log.getvalue()


def required_missing(df: pd.DataFrame, meta: dict) -> list:
    need = ['date_col', 'no_col', 'key_col', 'acct_col', 'debit_col', 'credit_col']
    return [meta[k] for k in need if meta[k] not in df.columns]
