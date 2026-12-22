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
import re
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


_SHEET_CODE = re.compile(r'^\d+_(.+?)\((\d{3,})\)\s*$')


def _attach_ledger_codes(eng, df: pd.DataFrame, comp_dir: str) -> pd.DataFrame:
    """분개장에 계정코드가 없으면 더존 원장 시트명('1_보통예금(10301)')에서 계정코드 열을 붙인다.

    graphy처럼 분개장엔 계정명만 있고 '코드' 열은 거래처코드인 회사는 코드가 없어 계정그룹이
    계정명 규칙에만 의존해 90개가 미분류였다(2026-12-22). 계정명 1개 = 코드 1개인 것만 쓰고,
    이름이 같은 계정이 여러 코드면 비워 둔다. 계정코드 열이 이미 있거나 원장이 없으면 그대로.
    """
    acct = eng.COL_ACCOUNT
    if '계정코드' in df.columns or '계정과목코드' in df.columns or '상위계정코드' in df.columns:
        return df
    names = df[acct].fillna('').astype(str).str.strip()
    if names.str.match(r'^\s*[\[(]?\d{3,}[\])]?\s').mean() > 0.5:   # 계정명에 코드가 이미 붙어 있음
        return df
    pairs = {}
    try:
        import openpyxl
        for path in eng._find_current_ledger_files(os.path.join(comp_dir, 'data', 'current')):
            wb = openpyxl.load_workbook(path, read_only=True)
            try:
                for sn in wb.sheetnames:
                    m = _SHEET_CODE.match(str(sn))
                    if m:
                        pairs.setdefault(eng._acct_match_key(m.group(1).strip()), set()).add(m.group(2))
            finally:
                wb.close()
    except Exception:
        return df
    code_map = {k: next(iter(v)) for k, v in pairs.items() if len(v) == 1}
    if not code_map:
        return df
    df = df.copy()
    df['계정코드'] = names.map(eng._acct_match_key).map(code_map).fillna('')
    return df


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
    df = _attach_ledger_codes(eng, df, comp_dir)
    meta = {
        'date_col': eng.COL_DATE, 'no_col': eng.COL_JOURNAL_ID, 'key_col': eng.COL_JOURNAL_KEY,
        'acct_col': eng.COL_ACCOUNT, 'vendor_col': eng.COL_CLIENT, 'memo_col': eng.COL_DESC,
        'debit_col': eng.COL_DEBIT, 'credit_col': eng.COL_CREDIT,
    }
    return df, meta, log.getvalue()


def required_missing(df: pd.DataFrame, meta: dict) -> list:
    need = ['date_col', 'no_col', 'key_col', 'acct_col', 'debit_col', 'credit_col']
    return [meta[k] for k in need if meta[k] not in df.columns]
