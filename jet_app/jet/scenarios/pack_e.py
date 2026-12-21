# -*- coding: utf-8 -*-
"""팩 E. 차입·유동성·자금."""
import pandas as pd

from jet.scenarios.base import (EXTRA, NoAccount, amount_at_least, group_lines, has_group, holiday, lacks_group,
                                near_period_end, near_period_end_both, reason, scenario, side_amount, side_text,
                                split_hits, vendor_of)


@scenario(id='E02', pack='E', name='상환 상대계정 이상', old_id='R11-02', groups=['차입금'],
          cond='차변에 차입금이 있고, 대변에 현금예금·차입금이 아닌 계정이 있는 전표',
          follow_up='대환·면제·출자전환 여부 확인')
def e02(ctx):
    m = has_group(ctx, 'debit', ['차입금']) & lacks_group(ctx, 'credit', ['현금예금', '차입금'])
    return reason(m, '차변 포함: 차입금 / 대변 제외: 현금예금, 차입금')


# ── 3단계 추가 ──
LOAN, CASH = ['차입금'], ['현금예금']


@scenario(id='E01', pack='E', name='차입 상대계정 이상', old_id='R11-01', groups=LOAN,
          cond='대변에 차입금이 있고, 차변에 현금예금·차입금이 아닌 계정이 있는 전표',
          follow_up='약정서와 실행일 확인. 금융기관 조회서와 대사')
def e01(ctx):
    m = has_group(ctx, 'credit', LOAN) & lacks_group(ctx, 'debit', ['현금예금', '차입금'])
    return reason(m, '대변 포함: 차입금 / 차변 제외: 현금예금, 차입금')


@scenario(id='E03', pack='E', name='이자비용 감소·이전', old_id='R11-03', groups=['이자비용'],
          cond='이자비용이 대변에 기록되거나 차변이 음수인 전표(자산 대체 포함)',
          follow_up='이자 재계산. 자본화 대상과 기간 확인')
def e03(ctx):
    return reason(has_group(ctx, 'credit', ['이자비용']), '대변 포함: 이자비용(음수 차변 포함)')


@scenario(id='E04', pack='E', name='유동성 재분류', tier=EXTRA, old_id='R11-04', groups=LOAN, params=['days_near_end'],
          cond='결산일 이전 {days_near_end}일 이내, 차변·대변에 서로 다른 차입금 계정이 있는 전표',
          follow_up='만기와 약정 위반 여부로 유동성 분류 확인')
def e04(ctx):
    ln = ctx.lines[group_lines(ctx, LOAN)]
    d = ln[ln['debit'] > 0].groupby('voucher_key')['acct_code'].agg(set)
    c = ln[ln['credit'] > 0].groupby('voucher_key')['acct_code'].agg(set)
    both = d.index.intersection(c.index)
    diff = [k for k in both if d[k] != c[k]]
    m = pd.Series(ctx.vouchers.index.isin(diff), index=ctx.vouchers.index) & near_period_end(ctx, ctx.p('days_near_end'))
    return reason(m, '차입금 계정 간 대체; 결산일 전')


@scenario(id='E05', pack='E', name='매출채권 할인·매각', tier=EXTRA, old_id='R11-05', groups=['매출채권'],
          cond='대변에 매출채권, 차변에 영업외비용(처분손실)이 있는 전표',
          follow_up='소구권 유무로 제거 요건 검토. 우발부채와 차입금 처리 확인')
def e05(ctx):
    m = has_group(ctx, 'credit', ['매출채권']) & has_group(ctx, 'debit', ['영업외비용'])
    return reason(m, '대변 포함: 매출채권 / 차변 포함: 영업외비용')


@scenario(id='E07', pack='E', name='기말 예금 간 이체', tier=EXTRA, old_id='R09-05', groups=CASH, params=['days_near_end'],
          cond='결산일 전후 {days_near_end}일 이내, 차변·대변에 모두 현금예금이 있는 전표',
          follow_up='양쪽 통장의 입출금일 확인. 잔액 이중 계상 여부 검토')
def e07(ctx):
    m = near_period_end_both(ctx, ctx.p('days_near_end')) & has_group(ctx, 'debit', CASH) & has_group(ctx, 'credit', CASH)
    return reason(m, '차변 포함: 현금예금 / 대변 포함: 현금예금; 결산일 전후')


@scenario(id='E08', pack='E', name='자금 유출 후 자산·임시계정 처리', old_id='R09-01', groups=CASH,
          cond='대변에 현금예금, 차변에 대여금·가지급금·가수금·임시계정·영업외비용이 있는 전표',
          follow_up='이체확인증의 수취인과 거래처 비교. 승인 문서 확인')
def e08(ctx):
    inc = ['대여금·가지급금', '가수금·임시계정', '영업외비용']
    m = has_group(ctx, 'credit', CASH) & has_group(ctx, 'debit', inc)
    return reason(m, side_text({'차변 포함': inc, '대변 포함': CASH}))


@scenario(id='E09', pack='E', name='분할 지급', old_id='R09-02', groups=CASH, params=['dup_days', 'approval_limit'],
          cond='같은 거래처(예금 아닌 라인의 거래처)에 {dup_days}일 이내 2회 이상 예금 출금했고 건별로는 전결 한도({approval_limit}) 미만, 합계는 이상',
          follow_up='계약·발주를 묶어 실제 거래 단위 확인. 전결 회피 여부 판단')
def e09(ctx):
    amt = side_amount(ctx, group_lines(ctx, CASH), 'credit')
    payee = vendor_of(ctx, ~group_lines(ctx, CASH))      # 은행 라인이 아닌 상대 라인의 거래처
    pay = pd.DataFrame({'key': payee, 'date': ctx.vouchers['date'], 'voucher_key': ctx.vouchers.index, 'amt': amt})
    return split_hits(ctx, pay[pay['amt'] > 0], ctx.p('dup_days'), ctx.p('approval_limit'))


CASH_ON_HAND = r'^현금$|시재|소액현금'


@scenario(id='E10', pack='E', name='고액 시재 거래', tier=EXTRA, old_id='R09-03', params=['min_amount_ratio'],
          cond='현금(시재) 계정 라인 금액이 추출 하한 이상인 전표',
          follow_up='경유계정으로 쓰이는지 먼저 확인. 실제 현금 거래면 영수증과 시재 실사 확인')
def e10(ctx):
    ln = ctx.lines
    cash = ln['acct_name'].str.contains(CASH_ON_HAND, regex=True, na=False)
    if not cash.any():
        raise NoAccount('분개장에 현금(시재) 계정 없음')
    big = ln[cash & (ln['amount'] >= ctx.min_amount)]
    return big.groupby('voucher_key')['amount'].max().map(lambda a: f'현금 시재 라인 {a:,.0f}원')


@scenario(id='E11', pack='E', name='휴일 출금', tier=EXTRA, old_id='R09-04', groups=CASH, params=['min_amount_ratio'],
          cond='토·일·공휴일 전표일자이고 대변에 현금예금이 있으며 전표금액 추출 하한 이상',
          follow_up='통장 거래일과 전표일 비교. 이체 권한자 확인')
def e11(ctx):
    m = holiday(ctx) & has_group(ctx, 'credit', CASH) & amount_at_least(ctx, ctx.min_amount)
    return reason(m, '휴일 예금 출금 ' + ctx.vouchers['date'].dt.strftime('%Y-%m-%d (%a)'))
