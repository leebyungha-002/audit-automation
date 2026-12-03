"""
daeilenc 전용 전처리 (더존 위하고)
(2026-12-03 blue sky 요청: 계정별원장이 .xls라 4번 TB_TO_GL_TEST 시트가 안 나오던 문제).

1) 계정별원장 .xls → '{원본명}_변환.xlsx' (엔진은 .xlsx 원장만 읽음). 원장은 이미 계정 1개 =
   시트 1개, 공용 더존 7열(날짜/적요란/코드/거래처/차변/대변/잔액) 형식이라 행은 그대로 옮긴다
   ('날짜' 머리글 행 다음부터 — 제목 줄이 있든 없든 동작). 원본이 안 바뀌면 재생성 안 함.
2) 원장 시트명을 분개장의 같은 5자리 코드 계정명으로 맞춤 — 원장은 '복리후생비(51100)'·
   '복리후생비(81100)'처럼 제조/판관 구분이 없고 분개장은 '복리후생비(제)'·'복리후생비(판)'.
   분개장에 없는 코드(당기 거래 없는 계정)는 원장 이름 그대로.
분개장(df) 자체는 바꾸지 않는다.
"""
import os
import re

import openpyxl
import pandas as pd
import xlrd

_DIR = os.path.dirname(os.path.abspath(__file__))
_LEDGER_DIRS = [os.path.join(_DIR, 'data', 'current'), os.path.join(_DIR, 'data', 'previous')]
_SHEET_RE = re.compile(r'^(\d+)_(.+)\((\d+)\)\s*$')
_HEADER = ['날짜', '적요란', '코드', '거래처', '차변', '대변', '잔액']
CODE_COL, ACCT_COL = '계정과목코드', '계정과목'
_TAG = '[daeilenc/preprocess]'


def _ledger_sources() -> list:
    out = []
    for d in _LEDGER_DIRS:
        if os.path.isdir(d):
            out += [os.path.join(d, f) for f in sorted(os.listdir(d))
                    if f.endswith('.xls') and '계정별원장' in f and not f.startswith('~$')]
    return out


def _sheet_title(idx: str, name: str, code: str) -> str:
    suffix = f'({code})'
    room = 31 - len(idx) - 1 - len(suffix)
    name = re.sub(r'[\\/*?:\[\]]', ' ', name)[:room]
    return f'{idx}_{name}{suffix}'


def _convert(src: str, journal_names: dict) -> None:
    out_path = os.path.splitext(src)[0] + '_변환.xlsx'
    if os.path.isfile(out_path) and os.path.getmtime(out_path) >= max(os.path.getmtime(src),
                                                                     os.path.getmtime(__file__)):
        return
    book = xlrd.open_workbook(src)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    n_sheet, renamed, total_dr, total_cr = 0, 0, 0.0, 0.0
    for sname in book.sheet_names():
        m = _SHEET_RE.match(sname)
        if not m:
            continue
        idx, lname, code = m.group(1), m.group(2).strip(), m.group(3)
        name = journal_names.get(int(code), lname)
        renamed += name != lname
        sh = book.sheet_by_name(sname)
        ws = wb.create_sheet(_sheet_title(idx, name, code))
        ws.append(_HEADER)
        n_sheet += 1
        start = next((r + 1 for r in range(sh.nrows)
                      if str(sh.cell_value(r, 0)).strip() == '날짜'), None)
        if start is None:
            continue
        for r in range(start, sh.nrows):
            row = [sh.cell_value(r, c) if c < sh.ncols else None for c in range(7)]
            row = [None if v == '' else v for v in row]
            ws.append(row)
            desc = str(row[1] or '')
            if '전기이월' not in desc and '[' not in desc:   # 월계·누계 집계행·이월 제외
                total_dr += row[4] if isinstance(row[4], (int, float)) else 0
                total_cr += row[5] if isinstance(row[5], (int, float)) else 0
    wb.save(out_path)
    print(f'  {_TAG} 계정별원장 변환: {os.path.basename(src)} → {os.path.basename(out_path)} '
          f'({n_sheet}개 계정, 분개장 계정명으로 바꾼 시트 {renamed}개, '
          f'원장 거래 차변 {total_dr:,.0f} / 대변 {total_cr:,.0f})')


def preprocess(df: pd.DataFrame) -> pd.DataFrame:
    cols = [str(c).strip() for c in df.columns]
    if CODE_COL not in cols or ACCT_COL not in cols:
        print(f'  {_TAG} 계정과목코드/계정과목 컬럼 없음 → 원장 변환 건너뜀')
        return df
    d = df.copy()
    d.columns = cols
    codes = pd.to_numeric(d[CODE_COL], errors='coerce')
    acct = d[ACCT_COL].astype(str).str.strip()
    journal_names = {}
    for c, n in zip(codes, acct):
        if pd.notna(c):
            journal_names.setdefault(int(c), n)
    for src in _ledger_sources():
        _convert(src, journal_names)
    return df
