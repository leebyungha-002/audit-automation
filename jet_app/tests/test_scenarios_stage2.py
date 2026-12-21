# -*- coding: utf-8 -*-
"""2단계 시나리오 단위 테스트 — 이상 전표를 심어 정확히 그 전표만 잡히는지 확인(경계값 포함)."""
import pandas as pd
import pytest

from conftest import META, engine_frame
from jet import engine
from jet.groups.mapper import account_table, attach_groups
from jet.io.normalize import normalize
from jet.scenarios.base import Context

MAT = 1_000_000_000          # 추출 하한 = 5% = 50,000,000
LIMIT = 50_000_000
PERIOD_END = '2026-10-31'


def make_ctx(rows, vendors=None, **params):
    df = engine_frame(rows)
    if vendors is not None:
        df['거래처명'] = vendors
    lines, _ = normalize(df, dict(META))
    acc = account_table(lines)
    lines = attach_groups(lines, acc)
    return Context(lines, acc, engine.load_params({'materiality': MAT, **params}), PERIOD_END)


def hits(ctx, sid):
    r = engine.run_all(ctx, [sid])[0]
    return r['status'], set(ctx.vouchers.loc[r['hits'].index, 'voucher_no'])


def pair(date, no, dr, cr, amt, memo='정상 거래'):
    return [(date, no, dr, amt, 0, memo), (date, no, cr, 0, amt, memo)]


def test_a01_period_end_amount_boundary():
    rows = (pair('2026-10-21', 'V1', '[81100]복리후생비', '[10300]보통예금', LIMIT)          # 정확히 10일 전·하한 → 추출
            + pair('2026-10-20', 'V2', '[81100]복리후생비', '[10300]보통예금', LIMIT * 2)    # 11일 전 → 제외
            + pair('2026-10-31', 'V3', '[81100]복리후생비', '[10300]보통예금', LIMIT - 1)    # 하한 미만 → 제외
            + pair('2026-10-31', 'V4', '[10300]보통예금', '[10800]외상매출금', LIMIT * 3))   # 손익 없음 → 제외
    assert hits(make_ctx(rows), 'A01') == ('추출', {'V1'})


def test_a05_keyword_and_short_memo():
    rows = (pair('2026-03-02', 'V1', '[81100]복리후생비', '[10300]보통예금', LIMIT, '오류 정정분')
            + pair('2026-03-02', 'V2', '[81100]복리후생비', '[10300]보통예금', LIMIT, '식대')     # 2자 이하
            + pair('2026-03-02', 'V3', '[81100]복리후생비', '[10300]보통예금', LIMIT - 1, '취소')  # 하한 미만
            + pair('2026-03-02', 'V4', '[81100]복리후생비', '[10300]보통예금', LIMIT, '3월 직원 식대'))
    assert hits(make_ctx(rows), 'A05') == ('추출', {'V1', 'V2'})
    rows = [('2026-03-02', 'V5', '[81100]복리후생비', LIMIT, 0, ''), ('2026-03-02', 'V5', '[10300]보통예금', 0, LIMIT, '')]
    assert hits(make_ctx(rows), 'A05') == ('추출', {'V5'})       # 빈 적요


def test_a06_rare_account():
    rows = []
    for i in range(6):   # 복리후생비 6건 → 희소 아님
        rows += pair('2026-02-0%d' % (i + 1), f'N{i}', '[81100]복리후생비', '[10300]보통예금', 1000)
    rows += pair('2026-02-10', 'R1', '[83300]광고선전비', '[10300]보통예금', 1000)
    # 보통예금은 7건, 광고선전비 1건 → R1만
    assert hits(make_ctx(rows, rare_count=5), 'A06') == ('추출', {'R1'})


def test_a07_negative_and_reversal_pair():
    rows = (pair('2026-05-01', 'V1', '[81100]복리후생비', '[25300]미지급금', 7000)
            + pair('2026-05-20', 'V2', '[25300]미지급금', '[81100]복리후생비', 7000)       # 19일 뒤 반대 → 쌍
            + pair('2026-05-01', 'V3', '[81200]여비교통비', '[25300]미지급금', 9000)
            + pair('2026-07-01', 'V4', '[25300]미지급금', '[81200]여비교통비', 9000)       # 61일 → 쌍 아님
            + [('2026-06-01', 'V5', '[81400]통신비', -300, 0, '정정'), ('2026-06-01', 'V5', '[10300]보통예금', 0, -300, '정정')])
    assert hits(make_ctx(rows), 'A07') == ('추출', {'V1', 'V2', 'V5'})
    # 거래처가 빈 라인끼리는 쌍으로 보지 않음
    assert hits(make_ctx(rows[:4], vendors=[''] * 4), 'A07') == ('추출 없음', set())


def test_d01_d02_d03():
    rows = (pair('2026-04-01', 'V1', '[20600]기계장치', '[52000]수선비', 1000)             # 비용 → 자산
            + pair('2026-04-02', 'V2', '[20600]기계장치', '[25300]미지급금', 1000, '펌프 교체')  # 수선 단어
            + pair('2026-04-03', 'V3', '[20600]기계장치', '[21400]건설중인자산', 1000, '본계정 대체')
            + pair('2026-04-04', 'V4', '[20600]기계장치', '[25300]미지급금', 1000, '신규 설비 취득'))
    ctx = make_ctx(rows)
    assert hits(ctx, 'D01') == ('추출', {'V1'})
    assert hits(ctx, 'D02') == ('추출', {'V2'})
    assert hits(ctx, 'D03') == ('추출', {'V3'})


def test_e02_repayment_counterpart():
    rows = (pair('2026-06-30', 'V1', '[26000]단기차입금', '[10300]보통예금', 5000)           # 정상 상환
            + pair('2026-06-30', 'V2', '[26000]단기차입금', '[29300]장기차입금', 5000)       # 차입금 간 대체 → 제외
            + pair('2026-06-30', 'V3', '[26000]단기차입금', '[25300]미지급금', 5000))         # 이상
    assert hits(make_ctx(rows), 'E02') == ('추출', {'V3'})


def test_f05_officer_keyword_limit():
    rows = (pair('2026-08-01', 'V1', '[81100]복리후생비', '[10300]보통예금', 10_000_000, '대표이사 경조금')
            + pair('2026-08-01', 'V2', '[81100]복리후생비', '[10300]보통예금', 9_999_999, '대표이사 경조금')
            + pair('2026-08-01', 'V3', '[81100]복리후생비', '[10300]보통예금', 20_000_000, '직원 경조금'))
    assert hits(make_ctx(rows), 'F05') == ('추출', {'V1'})
    rows = pair('2026-08-01', 'V4', '[81100]복리후생비', '[10300]보통예금', 20_000_000, '경조금')
    assert hits(make_ctx(rows, vendors=['(주)회장상사'] * 2), 'F05') == ('추출', {'V4'})   # 거래처 키워드


def test_status_no_account():
    rows = pair('2026-04-01', 'V1', '[81100]복리후생비', '[10300]보통예금', 1000)
    r = engine.run_all(make_ctx(rows), ['D01', 'E02'])
    assert [x['status'] for x in r] == ['해당계정 없음', '해당계정 없음']


def test_daily_restart_voucher_numbers_kept_apart():
    """전표번호가 매일 1부터 다시 시작해도 다른 날 전표가 섞이지 않는다."""
    rows = (pair('2026-10-30', '1', '[81100]복리후생비', '[10300]보통예금', LIMIT)
            + pair('2026-10-31', '1', '[10300]보통예금', '[10800]외상매출금', LIMIT))
    ctx = make_ctx(rows)
    assert len(ctx.vouchers) == 2
    status, got = hits(ctx, 'A01')
    assert status == '추출' and len(got) == 1


@pytest.mark.slow
def test_regression_ds_eco():
    """기존 결과(reference/)와 전표 단위 완전 일치. 자료가 없으면 건너뜀(~30초)."""
    from jet import regression
    from jet.cli import prepare
    if not regression.reference_file():
        pytest.skip('reference/ 기존 결과 없음')
    try:
        res = prepare('ds-eco')
    except Exception as e:   # 회사 자료가 없는 PC
        pytest.skip(f'ds-eco 자료 없음: {e}')
    ctx = Context(res['lines'], res['accounts'], engine.load_params({'materiality': regression.MATERIALITY}),
                  regression.PERIOD_END)
    results = engine.run_all(ctx, list(regression.MAP))
    cmp = regression.compare(ctx, results, regression.load_reference())
    assert (cmp['새로만 추출'] == 0).all() and (cmp['기존만 추출'] == 0).all(), cmp.to_string()
    assert dict(zip(cmp['ID'], cmp['새 전표 수'])) == regression.EXPECTED
    union = set().union(*[set(r['hits'].index) for r in results])
    assert len(union) == regression.EXPECTED_UNION
