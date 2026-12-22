# -*- coding: utf-8 -*-
"""명령줄 실행.

  python -m jet list                          회사 목록
  python -m jet inspect --company ds-eco      1단계: 표준 테이블·계정그룹·0단계 검증 → 검증 엑셀
  python -m jet run --company ds-eco --materiality 1375311340 [--period-end 2026-10-31] [--regress]
                                              시나리오 실행 → output/<회사>/JET_결과_*.xlsx(6시트)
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
    if lines.empty:
        # 0건이면 계정표가 열 없이 만들어져 KeyError('계정코드')로 죽었다(brantree 2026-12-22,
        # 당기 전표일자가 비어 전부 '일자 없음'으로 제외됨) — 원인이 보이게 막는다.
        drop = ', '.join(f'{k} {v:,}' for k, v in norm_report.items()
                         if str(k).startswith('제외') and v)
        raise LoadError(f'표준 라인 0건 — 당기 분개장 행이 모두 제외됨({drop or "원본 0행"}). '
                        f'회사 전처리의 전표일자·전표번호 열을 확인하세요')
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


def cmd_run(args):
    from jet import pipeline, regression, risk
    try:
        res = prepare(args.company, args.root)
    except LoadError as e:
        print(f'[오류] {e}')
        sys.exit(1)
    prof = res['profile']
    materiality = args.materiality or prof['params'].get('materiality')
    if not materiality:
        print('[오류] 전체 중요성(--materiality)을 입력하세요(한 번 입력하면 프로필에 저장됨)')
        sys.exit(1)
    period_end = args.period_end or prof['params'].get('period_end')
    ctx = pipeline.build_context(res, materiality, period_end)
    drafts = risk.draft_answers(ctx)
    answers = {**{q: a for q, (a, _) in drafts.items()}, **prof['answers']}   # 저장된 답변이 우선
    out = pipeline.run(res, materiality, period_end, answers=answers, exclude_low=args.exclude_low,
                       floor_all=not args.no_floor_all)
    ctx, results = out['ctx'], out['results']
    prof['params'].update({'materiality': materiality, **({'period_end': str(period_end)} if args.period_end else {})})
    profile.save(args.company, prof)
    print(f'[{args.company}] 결산일 {ctx.period_end:%Y-%m-%d}, 추출 하한 {ctx.min_amount:,.0f}원')
    unanswered = [q for q in risk.QUESTIONS if q not in prof['answers']]
    if unanswered:
        print(f'  위험 질문 미확정 {len(unanswered)}개 — 분개장 초안 {len(drafts)}개 반영, 나머지는 모름 처리'
              f'(화면에서 답변하면 프로필에 저장)')
    print(out['grades'][['팩', '이름', '등급']].to_string(index=False))
    print(out['summary'].to_string(index=False, formatters={'금액': '{:,.0f}'.format}))
    print(f'  추출 전표(중복 제외) {len(out["vouchers"]):,}개, 우선검토 {(out["vouchers"]["우선검토"] == "우선검토").sum() if len(out["vouchers"]) else 0}개')
    print(f'[완료] {out["path"]}')
    if args.regress:
        if not regression.reference_file():
            print('[회귀] reference/ 에 기존 결과 파일이 없습니다')
            return
        # 기존 결과(하한 일괄 적용 전 방식)와 비교하므로 하한 적용 전 추출 결과로 맞춘다
        base = [{**r, 'hits': r.get('hits_before_floor', r['hits'])} for r in results if r['id'] in regression.MAP]
        cmp = regression.compare(ctx, base, regression.load_reference())
        print('[회귀 검증] 기존 결과와 전표 단위 비교')
        print(cmp.to_string(index=False))


def main(argv=None):
    ap = argparse.ArgumentParser(prog='jet', description='JET(Journal Entry Test) 앱')
    ap.add_argument('--root', default=None, help='회사폴더 루트(기본: audit-automation/journal_analyzer)')
    common = argparse.ArgumentParser(add_help=False)
    common.add_argument('--root', default=argparse.SUPPRESS, help='회사폴더 루트(명령 뒤에 써도 됨)')
    sub = ap.add_subparsers(dest='cmd', required=True)
    sub.add_parser('list', help='회사 목록', parents=[common])
    p = sub.add_parser('inspect', help='1단계 검증(표준 테이블·계정그룹·0단계 검증)', parents=[common])
    p.add_argument('--company', required=True)
    p = sub.add_parser('run', help='시나리오 실행', parents=[common])
    p.add_argument('--company', required=True)
    p.add_argument('--materiality', type=float, default=None, help='전체 중요성 금액(원). 없으면 프로필 값')
    p.add_argument('--period-end', default=None, help='결산일(기본: 분개장 마지막 달 말일)')
    p.add_argument('--regress', action='store_true', help='reference/ 기존 결과와 전표 단위 비교')
    p.add_argument('--exclude-low', action='store_true', help='위험등급 낮음 팩 제외하고 실행(요약에 사유 기록)')
    p.add_argument('--no-floor-all', action='store_true',
                   help='추출 하한을 원래 하한이 있던 시나리오에만 적용(기본: 모든 시나리오, A13·F·G팩 예외)')
    args = ap.parse_args(argv)
    {'list': cmd_list, 'inspect': cmd_inspect, 'run': cmd_run}[args.cmd](args)
