# -*- coding: utf-8 -*-
"""1단계(표준 테이블·계정그룹·0단계 검증) 단위 테스트 — 합성 데이터만 사용."""
import pandas as pd

from conftest import engine_frame
from jet.checks.integrity import check_balance, check_gaps, period_info, run_checks
from jet.groups.mapper import account_table, assign_one, attach_groups, load_rules
from jet.io.normalize import normalize

RULES = load_rules()


def _base():
    return engine_frame([
        ('2026-01-05', '20260105-1', '[10300]보통예금', 1000, 0, '매출 입금'),
        ('2026-01-05', '20260105-1', '[10800]외상매출금', 0, 1000, '매출 입금'),
        ('2026-01-05', '20260105-2', '[81100]복리후생비', -500, 0, '정정'),        # 음수 차변
        ('2026-01-05', '20260105-2', '[10300]보통예금', 0, -500, '정정'),          # 음수 대변
        ('2026-01-06', '20260106-1', '[25300]미지급금', 300, 0, ''),
        ('2026-01-06', '20260106-1', '[10300]보통예금', 0, 200, ''),               # 차대 불일치(100)
        ('2026-01-06', '20260106-3', '[93100]이자비용', 50, 0, ''),                # 2번 결번
        ('2026-01-06', '20260106-3', '[10300]보통예금', 0, 50, ''),
        (None, '합계', '0', 1850, 1750, None),                                       # 합계 행
    ])


def test_normalize_code_negative_and_total_row(meta):
    lines, rep = normalize(_base(), meta)
    assert rep['제외: 합계·이월 행'] == 1 and len(lines) == 8
    assert set(lines['acct_code']) == {'10300', '10800', '81100', '25300', '93100'}
    assert '보통예금' in set(lines['acct_name'])
    neg = lines[lines['is_negative']]
    assert len(neg) == 2
    # 음수 차변 → 대변, 음수 대변 → 차변
    r = neg.set_index('acct_name')
    assert r.loc['복리후생비', 'debit'] == 0 and r.loc['복리후생비', 'credit'] == 500
    assert r.loc['보통예금', 'debit'] == 500 and r.loc['보통예금', 'credit'] == 0
    assert lines['src_row'].tolist()[:2] == [1, 2]


def test_optional_columns(meta):
    df = _base()
    df['작성자코드'] = 'U01'
    df['전표유형명'] = '일  반'
    lines, rep = normalize(df, meta)
    assert rep['선택 열'] == {'entered_by': '작성자코드', 'voucher_type': '전표유형명'}
    assert lines['voucher_type'].iloc[0] == '일반'


def test_balance_and_gaps(meta):
    lines, _ = normalize(_base(), meta)
    bal = check_balance(lines)
    assert bal['전표번호'].tolist() == ['20260106-1'] and bal['차이'].iloc[0] == 100
    gaps, how = check_gaps(lines)
    assert how.startswith('일자별') and gaps['결번'].tolist() == [2]
    per = period_info(lines)
    assert per['결산일(자동)'] == pd.Timestamp('2026-01-31') and per['중간감사 여부'] == '예'
    assert run_checks(lines)['summary']['상태'].tolist()[:2] == ['경고', '경고']


def test_gaps_running_numbers(meta):
    df = engine_frame([('2026-01-0%d' % d, str(n), '[10300]보통예금', 1, 1, '')
                       for d, n in ((1, 100), (2, 101), (3, 103))])
    lines, _ = normalize(df, meta)
    gaps, how = check_gaps(lines)
    assert how.startswith('기간 전체') and gaps['결번'].tolist() == [102]


def test_group_rules_reference_cases():
    """기존 JET 결과(ds-eco 7자리 코드)의 배정과 같아야 하는 대표 사례."""
    cases = {
        ('1090000', '외상매출대손충당금'): '대손충당금',
        ('1350000', '부가세대급금'): '부가세',
        ('1360000', '선납세금'): '법인세',
        ('2550000', '부가세예수금'): '부가세',
        ('2730000', '폐기물처분충당금'): '충당부채',
        ('2950000', '퇴직급여충당부채'): '충당부채',
        ('5370000', '폐기물처분충당금전입'): '매출원가·제조원가',
        ('2750000', '유동성리스부채'): '차입금',
        ('1760000', '장기금융상품'): '투자자산',
        ('8400000', '무형고정자산상각'): '감가상각비',
        ('8350000', '대손상각비'): '대손상각비',
        ('9310000', '이자비용'): '이자비용',
        ('3810000', '주식할인발행차금'): '자본',
        ('1880000', '임차보증금'): '미분류',
    }
    for (code, name), group in cases.items():
        assert assign_one(code, name, RULES)['계정그룹'] == group, (code, name)


def test_group_without_code_is_low_confidence():
    r = assign_one('', '보통예금', RULES)
    assert r['계정그룹'] == '현금예금' and r['신뢰도'] == '낮음'
    r = assign_one('', '복리후생비', RULES)
    assert r['계정그룹'] == '미분류'


def test_account_table_overrides_and_zero_lines(meta):
    lines, _ = normalize(_base(), meta)
    lines.loc[0, 'amount'] = 0                      # 금액 0 라인은 라인 수에서 빠짐
    acc = account_table(lines, {'25300': '매입채무'}, RULES)
    row = acc.set_index('계정코드').loc['25300']
    assert row['계정그룹'] == '매입채무' and row['배정 근거'] == '사용자 지정(프로필)'
    assert acc.set_index('계정코드').loc['10300', '당기 라인 수'] == 3
    out = attach_groups(lines, acc)
    assert out['acct_group'].notna().all()


def test_non_douzone_code_not_ranged():
    """회사 자체 코드(하이픈 포함)는 더존 범위로 대분류를 정하지 않는다."""
    r = assign_one('12320-01-00', '기구비품', RULES)
    assert r['대분류'] == '미상' and r['계정그룹'] == '미분류'
    r = assign_one('12125-02-00', '임차보증금', RULES)
    assert r['대분류'] == '미상'
