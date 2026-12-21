# -*- coding: utf-8 -*-
"""팩 D. 자산 과대·평가."""
from jet.scenarios.base import has_group, reason, scenario, text_has

FIXED = ['유형자산', '건설중인자산']
EXPENSE = ['매출원가·제조원가', '판관비·경비', '인건비', '이자비용']


@scenario(id='D01', pack='D', name='비용의 자산 대체', old_id='R06-01', groups=FIXED,
          cond='차변에 유형자산·건설중인자산, 대변에 비용(매출원가·제조원가, 판관비·경비, 인건비, 이자비용)이 있는 전표',
          follow_up='자본적 지출 요건 검토. 이자 자본화는 적격자산과 기간 확인')
def d01(ctx):
    m = has_group(ctx, 'debit', FIXED) & has_group(ctx, 'credit', EXPENSE)
    return reason(m, f'차변 포함: {", ".join(FIXED)} / 대변 포함: {", ".join(EXPENSE)}')


@scenario(id='D02', pack='D', name='수선 성격의 자산 취득', old_id='R06-02', groups=FIXED, params=['repair_words'],
          cond='차변에 유형자산·건설중인자산이 있고 적요에 수선 단어가 있는 전표',
          follow_up='견적서·준공서로 성능 향상 또는 내용연수 연장 여부 확인')
def d02(ctx):
    words = text_has(ctx, ctx.p('repair_words'))
    m = has_group(ctx, 'debit', FIXED) & words.ne('')
    return reason(m, f'차변 포함: {", ".join(FIXED)}; 적요 키워드: ' + words)


@scenario(id='D03', pack='D', name='건설중인자산 본계정 대체', old_id='R06-03', groups=['건설중인자산'],
          cond='대변에 건설중인자산이 있는 전표 전부(본계정 대체). 장기 체류 확인은 원장이 필요해 범위 제외',
          follow_up='준공일·가동일과 대체일 비교. 감가상각 개시 지연액 계산')
def d03(ctx):
    return reason(has_group(ctx, 'credit', ['건설중인자산']), '대변 포함: 건설중인자산')
