# -*- coding: utf-8 -*-
"""4~6단계: 합성 분개장으로 엔진 로딩 → 시나리오 → 점수 → 엑셀 6시트까지 끝까지 실행."""
import openpyxl
import pandas as pd
import pytest

from jet import pipeline, risk
from jet.cli import prepare
from make_synthetic import MATERIALITY, PERIOD_END, make


@pytest.fixture(scope='module')
def synthetic(tmp_path_factory):
    root = tmp_path_factory.mktemp('root')
    info = make(str(root))
    res = prepare('synthetic', str(root))
    out = pipeline.run(res, MATERIALITY, PERIOD_END, answers={}, out_dir=str(tmp_path_factory.mktemp('out')))
    return info, res, out


def test_planted_vouchers_are_extracted(synthetic):
    info, res, out = synthetic
    ctx = out['ctx']
    labels = set(zip(ctx.vouchers['date'].dt.strftime('%Y-%m-%d'), ctx.vouchers['voucher_no']))
    by_id = {r['id']: r for r in out['results']}
    for sid, planted in info['planted'].items():
        assert set(planted) <= labels, f'{sid}: 심은 전표가 불러온 분개장에 없음'
        hits = by_id[sid].get('hits_before_floor', by_id[sid]['hits'])   # 시나리오 탐지 자체를 본다
        got = set(zip(ctx.vouchers.loc[hits.index, 'date'].dt.strftime('%Y-%m-%d'),
                      ctx.vouchers.loc[hits.index, 'voucher_no']))
        assert set(planted) <= got, f'{sid}: 심은 전표 {set(planted) - got} 미추출'


def test_checks_and_balance(synthetic):
    _, res, _ = synthetic
    assert res['lines']['debit'].sum() == pytest.approx(res['lines']['credit'].sum())
    assert (res['checks']['summary'].set_index('항목').loc['전표별 차대 일치', '상태']) == '정상'


def test_grades_and_score():
    g = risk.pack_grades({q: '아니오' for q in risk.QUESTIONS})
    assert dict(zip(g['팩'], g['등급']))['A'] == '보통'                 # 팩 A 최소 보통
    assert set(g.loc[g['팩'] != 'A', '등급']) == {'낮음'}
    g = risk.pack_grades({'Q3': '예'}, {'B': ['낮음', '전년도 확인 결과 이슈 없음']})
    row = g.set_index('팩').loc['B']
    assert row['등급'] == '낮음' and '사용자 조정' in row['판단 근거']


def test_excel_five_sheets(synthetic):
    _, _, out = synthetic
    wb = openpyxl.load_workbook(out['path'])
    assert wb.sheetnames == ['요약', '추출전표', '시나리오별 전표', '전표라인', '파라미터·시나리오', '계정그룹']
    ws = wb['추출전표']
    head = [c.value for c in ws[1]]
    assert head[:9] == ['전표키', '일자', '전표번호', '전표금액', '걸린 시나리오', '시나리오 수', '우선순위 점수',
                        '우선검토', '추출 사유']
    dv = ws.data_validations.dataValidation
    assert dv and '왜곡 발견' in dv[0].formula1
    assert ws.freeze_panes and ws.auto_filter.ref
    assert ws.cell(2, 4).number_format == '#,##0' and ws.cell(2, 2).is_date
    scores = [ws.cell(r, 7).value for r in range(2, ws.max_row + 1)]
    assert scores == sorted(scores, reverse=True)
    assert len(out['vouchers']) == ws.max_row - 1


def test_exclude_low_packs(synthetic):
    _, res, _ = synthetic
    answers = {q: '아니오' for q in risk.QUESTIONS}
    out = pipeline.run(res, MATERIALITY, PERIOD_END, answers=answers, exclude_low=True, write=False)
    st = {r['id']: r['status'] for r in out['results']}
    assert st['B01'] == '제외(낮음 팩)' and st['A01'] != '제외(낮음 팩)'


def test_excel_sheet_links(synthetic):
    """요약 ID → 시나리오별 전표 → 추출전표 → 전표라인 연결(2026-12-22)."""
    _, _, out = synthetic
    wb = openpyxl.load_workbook(out['path'])
    by = wb['시나리오별 전표']
    head = [c.value for c in by[1]]
    assert head[:3] == ['ID', '시나리오', '전표키'] and head[-1] == '검토 결과(추출전표)'
    v = wb['추출전표']
    v_rows = {v.cell(r, 1).value: r for r in range(2, v.max_row + 1)}
    n = 0
    for r in range(2, by.max_row + 1):
        key = by.cell(r, 3).value
        link = by.cell(r, 3).hyperlink
        assert link is not None and link.location == f"'추출전표'!A{v_rows[key]}"
        assert str(by.cell(r, len(head)).value).startswith('=IF(')
        n += 1
    assert n >= len(v_rows)                     # 전표마다 시나리오 1개 이상
    s = wb['요약']
    ids = [c for row in s.iter_rows() for c in row if c.hyperlink is not None]
    assert ids and all(c.hyperlink.location.startswith("'시나리오별 전표'!A") for c in ids)
    for c in ids:                                # 링크 대상 행의 ID가 클릭한 ID와 같다
        row = int(c.hyperlink.location.split('!A')[1])
        assert by.cell(row, 1).value == c.value
    lr = wb['전표라인']
    first = v.cell(2, 1)
    row = int(first.hyperlink.location.split('!A')[1])
    assert lr.cell(row, 1).value == first.value and (row == 2 or lr.cell(row - 1, 1).value != first.value)


def test_floor_all(synthetic):
    """추출 하한 일괄 적용: 예외(A13·F·G팩) 외에는 하한 미만 전표가 없고, 뺀 건수가 기록된다(2026-12-22)."""
    from jet import engine
    _, _, out = synthetic
    ctx, amt = out['ctx'], out['ctx'].vouchers['amount']
    for r in out['results']:
        before, after = r['hits_before_floor'], r['hits']
        if engine.floor_exempt_reason(r['def']):
            assert len(after) == len(before) and r['floor_excluded'] == 0
        else:
            assert (amt.reindex(after.index) >= ctx.min_amount).all()
            assert r['floor_excluded'] == len(before) - len(after)
    s = out['summary']
    assert '하한 미만 제외' in s.columns and out['floor_note'].startswith('추출 하한')


def test_floor_all_off(synthetic):
    _, res, _ = synthetic
    off = pipeline.run(res, MATERIALITY, PERIOD_END, answers={}, write=False, floor_all=False)
    assert all('hits_before_floor' not in r for r in off['results']) and off['floor_note'] == ''
