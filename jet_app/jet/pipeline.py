# -*- coding: utf-8 -*-
"""한 번의 실행: 준비된 자료(prepare 결과) → 시나리오 → 팩 등급 → 점수 → 엑셀. CLI와 화면이 함께 쓴다."""
import os
from datetime import datetime

import pandas as pd

from jet import config, engine, risk
from jet.report.excel import write_report
from jet.scenarios.base import Context


def build_context(res: dict, materiality: float, period_end=None, param_overrides: dict = None) -> Context:
    params = engine.load_params({**res['profile'].get('params', {}), **(param_overrides or {}),
                                 'materiality': materiality})
    period_end = period_end or res['checks']['period']['결산일(자동)']
    return Context(res['lines'], res['accounts'], params, period_end)


def run(res: dict, materiality: float, period_end=None, answers: dict = None, grade_overrides: dict = None,
        exclude_low: bool = False, param_overrides: dict = None, write: bool = True, out_dir: str = None,
        floor_all: bool = True) -> dict:
    ctx = build_context(res, materiality, period_end, param_overrides)
    answers = answers if answers is not None else res['profile'].get('answers', {})
    grades = risk.pack_grades(answers, grade_overrides or res['profile'].get('grade_overrides', {}))
    results = engine.run_all(ctx)
    floor_note = ''
    if floor_all:
        n = engine.apply_floor_all(ctx, results)
        exempt = ', '.join([f'{k}({v})' for k, v in engine.FLOOR_EXEMPT_IDS.items()]
                           + [f'{k}팩({v})' for k, v in engine.FLOOR_EXEMPT_PACKS.items()])
        floor_note = (f'추출 하한 {ctx.min_amount:,.0f}원을 모든 시나리오에 적용 — 하한 미만 {n:,}건(시나리오별 중복 포함) 제외. '
                      f'예외(금액 무관 추출): {exempt}')
    note = ''
    if exclude_low:
        low = set(grades.loc[grades['등급'] == '낮음', '팩'])
        for r in results:
            if r['def'].pack in low:
                r.update(status='제외(낮음 팩)', hits=pd.Series(dtype=object), note='위험등급 낮음 팩 — 사용자가 제외 선택')
        if low:
            note = f'위험등급 낮음 팩({", ".join(sorted(low))})은 사용자 선택으로 실행에서 제외'
    vouchers = risk.score_vouchers(ctx, results, grades, int(ctx.p('review_cap')))
    out = {'ctx': ctx, 'results': results, 'grades': grades, 'vouchers': vouchers, 'answers': answers,
           'summary': engine.summary_table(ctx, results), 'path': None, 'floor_note': floor_note}
    if write:
        path = os.path.join(out_dir or config.company_output_dir(res['company']),
                            f'JET_결과_{res["company"]}_{datetime.now():%Y%m%d_%H%M}.xlsx')
        out['path'] = write_report(path, res['company'], ctx, res, results, grades, vouchers, answers, note,
                                   floor_note=floor_note)
    return out
