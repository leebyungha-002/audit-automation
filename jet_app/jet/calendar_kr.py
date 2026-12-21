# -*- coding: utf-8 -*-
"""휴일 판정 — 주말 + 양력 고정 공휴일 + (있으면) 공휴일표 엑셀.

holidays 패키지는 쓰지 않는다. 설·추석·부처님오신날·대체공휴일·임시공휴일은 날짜가 해마다 달라
config/holidays.xlsx(열: 일자[, 명칭])에 넣어야 반영된다. 없으면 결과 요약에 그 사실을 적는다.
"""
import os

import pandas as pd

from jet import config

FIXED = {(1, 1), (3, 1), (5, 5), (6, 6), (8, 15), (10, 3), (10, 9), (12, 25)}   # 신정·삼일절·어린이날·현충일·광복절·개천절·한글날·성탄절
HOLIDAY_FILE = os.path.join(config.CONFIG_DIR, 'holidays.xlsx')


def load_holiday_table(path: str = HOLIDAY_FILE) -> set:
    if not os.path.isfile(path):
        return set()
    df = pd.read_excel(path)
    col = next((c for c in df.columns if '일자' in str(c) or '날짜' in str(c)), df.columns[0])
    return set(pd.to_datetime(df[col], errors='coerce').dropna().dt.normalize())


def is_holiday(dates: pd.Series, table: set = None) -> pd.Series:
    """주말·고정 공휴일·공휴일표 날짜이면 True."""
    table = load_holiday_table() if table is None else table
    d = pd.to_datetime(dates).dt.normalize()
    weekend = d.dt.dayofweek >= 5
    fixed = pd.Series([(x.month, x.day) in FIXED if pd.notna(x) else False for x in d], index=d.index)
    listed = d.isin(table) if table else False
    return weekend | fixed | listed


def holiday_note(table: set = None) -> str:
    table = load_holiday_table() if table is None else table
    if table:
        return f'공휴일표 적용({len(table)}일) + 주말·양력 고정 공휴일'
    return '주말·양력 고정 공휴일만 적용 — 설·추석·대체공휴일은 config/holidays.xlsx를 넣어야 반영됨'
