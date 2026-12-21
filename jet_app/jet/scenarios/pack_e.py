# -*- coding: utf-8 -*-
"""팩 E. 차입·유동성·자금."""
from jet.scenarios.base import has_group, lacks_group, reason, scenario


@scenario(id='E02', pack='E', name='상환 상대계정 이상', old_id='R11-02', groups=['차입금'],
          cond='차변에 차입금이 있고, 대변에 현금예금·차입금이 아닌 계정이 있는 전표',
          follow_up='대환·면제·출자전환 여부 확인')
def e02(ctx):
    m = has_group(ctx, 'debit', ['차입금']) & lacks_group(ctx, 'credit', ['현금예금', '차입금'])
    return reason(m, '차변 포함: 차입금 / 대변 제외: 현금예금, 차입금')
