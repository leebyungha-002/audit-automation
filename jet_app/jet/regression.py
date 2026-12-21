# -*- coding: utf-8 -*-
"""회귀 검증 — 기존 JET 테스트 B 결과(reference/)의 절차별 전표 목록과 새 시나리오 결과를 전표 단위로 비교.

기준: ds-eco 2026-01-01~10-31 분개장, 전체 중요성 1,375,311,340원(추출 하한 68,765,567원), 결산일 2026-10-31.
기존 결과의 전표키는 '2026-10-31|199' 형식(일자|일자 내 번호)이므로 같은 형식의 라벨로 맞춰 비교한다.
"""
import glob
import os

import openpyxl
import pandas as pd

from jet import config

REF_GLOB = os.path.join(config.APP_DIR, 'reference', 'JET_B_*.xlsx')
MATERIALITY = 1_375_311_340
PERIOD_END = '2026-10-31'
MAP = {'A01': 'R01-01', 'A05': 'R01-06', 'A06': 'R01-07', 'A07': 'R01-08', 'D01': 'R06-01',
       'D02': 'R06-02', 'D03': 'R06-03', 'F05': 'R10-05', 'E02': 'R11-02'}
EXPECTED = {'A01': 13, 'A05': 38, 'A06': 30, 'A07': 283, 'D01': 2, 'D02': 8, 'D03': 2, 'F05': 43, 'E02': 26}
EXPECTED_UNION = 407


def reference_file() -> str:
    files = sorted(glob.glob(REF_GLOB))
    return files[-1] if files else None


def load_reference(path: str = None) -> dict:
    """{기존ID: {전표라벨: 추출 사유}} — 절차 시트의 첫 표(전표 목록)만 읽는다."""
    path = path or reference_file()
    wb = openpyxl.load_workbook(path, read_only=True)
    out = {}
    for old in MAP.values():
        rows, started = {}, False
        for r in wb[old].iter_rows(values_only=True):
            if r and r[0] == '전표키':
                if started:
                    break               # 두 번째 표(전체 라인) 시작 — 중단
                started = True
                continue
            if started:
                if not r or r[0] is None or '|' not in str(r[0]):
                    break
                rows[str(r[0])] = r[5]
        out[old] = rows
    return out


def voucher_labels(ctx) -> pd.Series:
    """전표키 → '일자|번호' (번호 앞의 yyyymmdd 접두어는 뗀다)."""
    v = ctx.vouchers
    ymd = v['date'].dt.strftime('%Y%m%d')
    no = v['voucher_no'].astype(str)
    stripped = [n[len(d):].lstrip('-_/') if n.startswith(d) else n for n, d in zip(no, ymd)]
    return v['date'].dt.strftime('%Y-%m-%d') + '|' + pd.Series(stripped, index=v.index)


def compare(ctx, results: list, ref: dict) -> pd.DataFrame:
    labels = voucher_labels(ctx)
    rows = []
    for r in results:
        old = MAP.get(r['id'])
        if not old:
            continue
        mine = set(labels[r['hits'].index])
        theirs = set(ref[old])
        rows.append({'ID': r['id'], '기존ID': old, '기존 전표 수': len(theirs), '새 전표 수': len(mine),
                     '일치': len(mine & theirs), '새로만 추출': len(mine - theirs), '기존만 추출': len(theirs - mine),
                     '새로만 예시': ', '.join(sorted(mine - theirs)[:3]),
                     '기존만 예시': ', '.join(sorted(theirs - mine)[:3])})
    return pd.DataFrame(rows)
