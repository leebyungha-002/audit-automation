# -*- coding: utf-8 -*-
"""팩 G. 인건비·경비 유용."""
import pandas as pd

from jet.scenarios.base import EXTRA, group_lines, has_group, reason, scenario, side_amount, split_hits, text_has, vendor_of

PAY, ENT = ['인건비'], ['접대비·기부금']


@scenario(id='G01', pack='G', name='이례적 급여', old_id='R12-01', groups=PAY, params=['spike_ratio'],
          cond='인건비 월 발생액이 월평균의 {spike_ratio}배 이상인 달의 인건비 차변 전표(정기 지급일 비교는 하지 않음)',
          follow_up='급여대장·인사명령 대사. 퇴사자나 가공 인원 여부 확인')
def g01(ctx):
    amt = side_amount(ctx, group_lines(ctx, PAY, 'debit'), 'debit')
    month = ctx.vouchers['date'].dt.to_period('M')
    months = pd.period_range(ctx.vouchers['date'].min(), ctx.vouchers['date'].max(), freq='M')
    mon = amt.groupby(month).sum().reindex(months, fill_value=0)
    mean = mon.mean()
    spike = mon[(mon >= ctx.p('spike_ratio') * mean) & (mon > 0)]
    m = (amt > 0) & month.isin(spike.index)
    return reason(m, month.astype(str) + ' 인건비 ' + month.map(mon).map('{:,.0f}'.format)
                  + f'원 (월평균 {mean:,.0f}원)')


@scenario(id='G02', pack='G', name='접대비·기부금 고액·분할', old_id='R12-02', groups=ENT,
          params=['approval_limit', 'dup_days'],
          cond='접대비·기부금 차변 금액이 전결 한도({approval_limit}) 이상이거나, 같은 거래처에 {dup_days}일 이내 '
               '한도 미만으로 나뉘어 합계가 한도 이상인 전표',
          follow_up='목적·상대방·승인 확인. 특수관계 단체 기부 여부 확인')
def g02(ctx):
    amt = side_amount(ctx, group_lines(ctx, ENT, 'debit'), 'debit')
    lim = ctx.p('approval_limit')
    big = amt >= lim
    out = reason(big, '접대비·기부금 ' + amt.map('{:,.0f}'.format) + f'원 ≥ 전결 한도')
    ev = pd.DataFrame({'key': vendor_of(ctx, group_lines(ctx, ENT)), 'date': ctx.vouchers['date'], 'voucher_key': ctx.vouchers.index, 'amt': amt})
    split = split_hits(ctx, ev[ev['amt'] > 0], ctx.p('dup_days'), lim)
    return pd.concat([out, split[~split.index.isin(out.index)]])


@scenario(id='G03', pack='G', name='환금성 물품 구입', tier=EXTRA, old_id='R12-03', params=['cash_like_words'],
          cond='차변에 비용(판관비·경비, 매출원가·제조원가, 접대비·기부금)이 있고 적요에 환금성 단어가 있는 전표',
          follow_up='지급대장과 수령인 확인. 남은 수량 실사')
def g03(ctx):
    w = text_has(ctx, ctx.p('cash_like_words'))
    m = has_group(ctx, 'debit', ['판관비·경비', '매출원가·제조원가', '접대비·기부금']) & w.ne('')
    return reason(m, '비용 차변; 적요 키워드: ' + w)
