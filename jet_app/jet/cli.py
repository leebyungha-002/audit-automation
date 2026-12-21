# -*- coding: utf-8 -*-
"""명령줄 실행.

  python -m jet list                          회사 목록
  python -m jet inspect --company ds-eco      1단계: 표준 테이블·계정그룹·0단계 검증 → 검증 엑셀
"""
import argparse
import os
import sys
from datetime import datetime

import pandas as pd

from jet import config, profile
from jet.checks.integrity import run_checks
from jet.groups.mapper import account_table, attach_groups
from jet.io.discover import list_companies
from jet.io.engine_adapter import LoadError, load_company, required_missing
from jet.io.normalize import normalize

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')


def prepare(company: str, root: str = None) -> dict:
    """엔진 로딩 → 표준 테이블 → 계정그룹 → 0단계 검증. 이후 단계(시나리오 실행)도 이 결과를 쓴다."""
    raw, meta, log = load_company(company, root)
    missing = required_missing(raw, meta)
    if missing:
        raise LoadError(f'필수 열 없음: {", ".join(missing)} — 회사 전처리 결과를 확인하세요')
    lines, norm_report = normalize(raw, meta)
    prof = profile.load(company)
    accounts = account_table(lines, prof['group_overrides'])
    lines = attach_groups(lines, accounts)
    checks = run_checks(lines)
    return {'company': company, 'lines': lines, 'accounts': accounts, 'checks': checks,
            'normalize': norm_report, 'engine_log': log, 'profile': prof}


def _write_inspect(res: dict) -> str:
    out_dir = config.company_output_dir(res['company'])
    path = os.path.join(out_dir, f'JET_1단계검증_{res["company"]}_{datetime.now():%Y%m%d_%H%M}.xlsx')
    norm = pd.DataFrame([{'항목': k, '값': (', '.join(f'{a}←{b}' for a, b in v.items()) if isinstance(v, dict) else v)}
                         for k, v in res['normalize'].items()])
    with pd.ExcelWriter(path, engine='xlsxwriter') as xw:
        res['checks']['summary'].to_excel(xw, sheet_name='검증요약', index=False)
        norm.to_excel(xw, sheet_name='표준테이블', index=False)
        res['accounts'].to_excel(xw, sheet_name='계정그룹', index=False)
        res['checks']['unbalanced'].to_excel(xw, sheet_name='차대불일치', index=False)
        res['checks']['gaps'].to_excel(xw, sheet_name='결번', index=False)
        for name, df in (('검증요약', res['checks']['summary']), ('표준테이블', norm), ('계정그룹', res['accounts'])):
            ws = xw.sheets[name]
            ws.freeze_panes(1, 0)
            ws.autofilter(0, 0, max(len(df), 1), max(len(df.columns) - 1, 0))
            for j, col in enumerate(df.columns):
                width = max([len(str(col))] + [len(str(x)) for x in df[col].head(500)]) + 2
                ws.set_column(j, j, min(width * 1.2, 60))
    return path


def cmd_list(args):
    rows = list_companies(args.root)
    print(pd.DataFrame(rows).to_string(index=False))


def cmd_inspect(args):
    try:
        res = prepare(args.company, args.root)
    except LoadError as e:
        print(f'[오류] {e}')
        sys.exit(1)
    n, acc, chk = res['normalize'], res['accounts'], res['checks']
    print(f'[{args.company}] 표준 테이블: {n["표준 라인 수"]:,}라인 / 전표 {n["전표 수"]:,}개 (계정 기준: {n["계정 기준"]})')
    print(f'  선택 열: {n["선택 열"] or "없음"}')
    print(f'  제외 행: 합계·이월 {n["제외: 합계·이월 행"]} / 일자 없음 {n["제외: 일자 없음"]} / 전표키 없음 {n["제외: 전표키 없음"]}'
          f' · 금액 0 라인 {n["금액 0 라인"]:,} · 음수 라인 {n["음수 금액 라인"]:,}')
    low = acc[acc['신뢰도'] == '낮음']
    print(f'  계정 {len(acc)}개 — 미분류 {(acc["계정그룹"] == "미분류").sum()}개, 신뢰도 낮음 {len(low)}개')
    lines = res['lines']
    print(f'  차변 합계 {lines["debit"].sum():,.0f} / 대변 합계 {lines["credit"].sum():,.0f}')
    print(chk['summary'].to_string(index=False))
    print(f'[완료] {_write_inspect(res)}')


def main(argv=None):
    ap = argparse.ArgumentParser(prog='jet', description='JET(Journal Entry Test) 앱')
    ap.add_argument('--root', default=None, help='회사폴더 루트(기본: audit-automation/journal_analyzer)')
    sub = ap.add_subparsers(dest='cmd', required=True)
    sub.add_parser('list', help='회사 목록')
    p = sub.add_parser('inspect', help='1단계 검증(표준 테이블·계정그룹·0단계 검증)')
    p.add_argument('--company', required=True)
    args = ap.parse_args(argv)
    {'list': cmd_list, 'inspect': cmd_inspect}[args.cmd](args)
