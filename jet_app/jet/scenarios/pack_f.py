# -*- coding: utf-8 -*-
"""팩 F. 특수관계자·대여금."""
import pandas as pd

from jet.scenarios.base import (EXTRA, amount_at_least, any_line, group_lines, has_group, lacks_group, reason, scenario,
                                text_has, windows, won)


@scenario(id='F05', pack='F', name='임원 관련 거래', old_id='R10-05', params=['officer_words', 'approval_limit'],
          cond='적요나 거래처에 임원 단어가 있고 전표금액이 전결 한도({approval_limit}) 이상',
          follow_up='업무 관련성 확인. 임원 보수·대여금과의 구분 검토')
def f05(ctx):
    words = text_has(ctx, ctx.p('officer_words'), cols=('memo', 'vendor'))
    limit = ctx.p('approval_limit')
    m = words.ne('') & amount_at_least(ctx, limit)
    return reason(m, '적요·거래처 키워드: ' + words + f'; 전표금액 {won(limit)} 이상')


# ── 3단계 추가 ──
LOAN = ['대여금·가지급금']


@scenario(id='F02', pack='F', name='대여금·가지급금 발생', old_id='R10-02', groups=LOAN,
          cond='차변에 대여금·가지급금이 있는 전표 전부',
          follow_up='약정서·이자율·상환계획 확인. 회수가능성과 사업상 합리성 평가')
def f02(ctx):
    return reason(has_group(ctx, 'debit', LOAN), '차변 포함: 대여금·가지급금')


@scenario(id='F03', pack='F', name='대여금의 비현금 감소', old_id='R10-03', groups=LOAN,
          cond='대변에 대여금·가지급금이 있고, 차변에 현금예금이 아닌 계정이 있는 전표',
          follow_up='상계·대물변제·면제 근거 확인. 손실 인식과 세무 영향 검토')
def f03(ctx):
    m = has_group(ctx, 'credit', LOAN) & lacks_group(ctx, 'debit', ['현금예금'])
    return reason(m, '대변 포함: 대여금·가지급금 / 차변 제외: 현금예금')


@scenario(id='F04', pack='F', name='일시 상환 후 재대여', old_id='R10-04', groups=LOAN, params=['link_days'],
          cond='대여금·가지급금이 상환(대변)된 뒤 {link_days}일 이내 같은 거래처에 다시 대여(차변)된 전표 쌍',
          follow_up='상환자금 원천 추적. 기말 잔액 은폐 여부 검토')
def f04(ctx):
    ln = ctx.lines[group_lines(ctx, LOAN)]
    vend = ln['vendor'].where(ln['vendor'] != '', ln['voucher_key'].map(ctx.vendor))
    ev = pd.DataFrame({'key': vend, 'date': ln['date'], 'voucher_key': ln['voucher_key'],
                       'side': (ln['debit'] > 0).map({True: '대여', False: '상환'})})
    ev = ev[ev['key'] != ''].drop_duplicates()
    pair = windows(ev, ctx.p('link_days'))
    if pair.empty:
        return pd.Series(dtype=object)
    rep_first = (pair['side_a'] == '상환') & (pair['side_b'] == '대여') & (pair['date_b'] >= pair['date_a'])
    rep_second = (pair['side_b'] == '상환') & (pair['side_a'] == '대여') & (pair['date_a'] >= pair['date_b'])
    pair = pair[rep_first | rep_second]
    out = {}
    for _, r in pair.iterrows():
        for k in (r['voucher_key_a'], r['voucher_key_b']):
            out[k] = f'상환 후 {ctx.p("link_days")}일 이내 재대여: {r["key"]}'
    return pd.Series(out, dtype=object)


@scenario(id='F06', pack='F', name='가수금 발생·상환', tier=EXTRA, old_id='R10-06', groups=['가수금·임시계정'],
          cond='가수금·임시계정이 변동된 전표',
          follow_up='자금 원천 확인. 매출 누락이나 대표자 자금 여부 검토')
def f06(ctx):
    return reason(any_line(ctx, group_lines(ctx, ['가수금·임시계정'])), '가수금·임시계정 변동')
