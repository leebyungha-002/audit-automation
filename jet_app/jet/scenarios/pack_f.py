# -*- coding: utf-8 -*-
"""팩 F. 특수관계자·대여금."""
from jet.scenarios.base import amount_at_least, reason, scenario, text_has, won


@scenario(id='F05', pack='F', name='임원 관련 거래', old_id='R10-05', params=['officer_words', 'approval_limit'],
          cond='적요나 거래처에 임원 단어가 있고 전표금액이 전결 한도({approval_limit}) 이상',
          follow_up='업무 관련성 확인. 임원 보수·대여금과의 구분 검토')
def f05(ctx):
    words = text_has(ctx, ctx.p('officer_words'), cols=('memo', 'vendor'))
    limit = ctx.p('approval_limit')
    m = words.ne('') & amount_at_least(ctx, limit)
    return reason(m, '적요·거래처 키워드: ' + words + f'; 전표금액 {won(limit)} 이상')
