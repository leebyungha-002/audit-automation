# -*- coding: utf-8 -*-
"""팩 D. 자산 과대·평가."""
import re

import pandas as pd

from jet.scenarios.base import (EXTRA, amount_at_least, any_line, group_lines, has_group, lacks_group, near_period_end,
                                near_period_end_both, reason, scenario, side_text, text_has)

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


# ── 3단계 추가 ──

@scenario(id='D04', pack='D', name='감가상각 상대계정 이상', tier=EXTRA, old_id='R06-04', groups=['감가상각누계액'],
          cond='대변에 감가상각누계액이 있고, 차변에 감가상각비·매출원가·제조원가가 아닌 계정이 있는 전표',
          follow_up='고정자산대장으로 상각비 재계산. 내용연수 변경 근거 확인')
def d04(ctx):
    ex = ['감가상각비', '매출원가·제조원가']
    m = has_group(ctx, 'credit', ['감가상각누계액']) & lacks_group(ctx, 'debit', ex)
    return reason(m, side_text({'대변 포함': ['감가상각누계액'], '차변 제외': ex}))


@scenario(id='D06', pack='D', name='자산 처분', tier=EXTRA, old_id='R06-05', groups=['유형자산'],
          cond='대변에 유형자산이 있는 전표(처분·대체)',
          follow_up='매매계약·입금 확인. 매수인이 특수관계자인지 확인. 처분손익 재계산')
def d06(ctx):
    return reason(has_group(ctx, 'credit', ['유형자산']), '대변 포함: 유형자산')


@scenario(id='D07', pack='D', name='기말 고액 취득', tier=EXTRA, old_id='R06-06', groups=FIXED,
          params=['days_near_end', 'min_amount_ratio'],
          cond='결산일 이전 {days_near_end}일 이내, 차변에 유형자산·건설중인자산이 있고 전표금액 추출 하한 이상',
          follow_up='실물과 검수일 확인. 미지급금 완전성 검토')
def d07(ctx):
    m = (near_period_end(ctx, ctx.p('days_near_end')) & has_group(ctx, 'debit', FIXED)
         & amount_at_least(ctx, ctx.min_amount))
    return reason(m, f'차변 포함: {", ".join(FIXED)}; 결산일 전 {ctx.p("days_near_end")}일 이내')


INV = ['재고자산']


@scenario(id='D08', pack='D', name='재고 상대계정 이상·원가 이연·타계정대체', old_id='R04-01~03', groups=INV,
          params=['min_amount_ratio'],
          cond='① 차변 재고자산 + 대변에 매입채무·현금예금·미지급금·비용·선급금·비용·매출원가·제조원가·재고자산이 아닌 계정 '
               '② 차변 재고자산 + 대변 매출원가·제조원가, 전표금액 추출 하한 이상 '
               '③ 대변 재고자산 + 차변에 매출원가·제조원가·재고자산·매입채무·현금예금·미지급금·비용이 아닌 계정',
          follow_up='입고증·매입계약 확인. 결산 원가계산서 재계산. 대체 사유와 사용부서 확인')
def d08(ctx):
    ex1 = ['매입채무', '현금예금', '미지급금·비용', '선급금·비용', '매출원가·제조원가', '재고자산']
    ex3 = ['매출원가·제조원가', '재고자산', '매입채무', '현금예금', '미지급금·비용']
    m1 = has_group(ctx, 'debit', INV) & lacks_group(ctx, 'credit', ex1)
    m2 = has_group(ctx, 'debit', INV) & has_group(ctx, 'credit', ['매출원가·제조원가']) & amount_at_least(ctx, ctx.min_amount)
    m3 = has_group(ctx, 'credit', INV) & lacks_group(ctx, 'debit', ex3)
    why = pd.Series('', index=ctx.vouchers.index)
    for m, t in ((m1, '상대계정 이상'), (m2, '원가의 재고 이연'), (m3, '타계정대체')):
        why[m] = why[m].where(why[m].eq(''), why[m] + '; ') + t
    return reason(m1 | m2 | m3, why)


@scenario(id='D09', pack='D', name='재고 평가손실·환입', groups=INV, params=['inventory_words'],
          cond='재고자산 라인이 있고 적요 또는 재고자산이 아닌 계정명(예: 재고자산평가손실)에 재고평가 단어가 있는 전표',
          follow_up='순실현가능가치 재계산. 기말 후 판매가격과 비교')
def d09(ctx):
    words = ctx.p('inventory_words')
    w = text_has(ctx, words)
    # 계정명은 재고 계정 자체를 빼고 본다(재고 계정 이름이 '폐기물'인 회사가 있음)
    pat = '|'.join(map(re.escape, words))
    acct = ~group_lines(ctx, INV) & ctx.lines['acct_name'].str.contains(pat, regex=True, na=False)
    acct_v = any_line(ctx, acct)
    w = w.where(w.ne('') | ~acct_v, '계정명')
    m = any_line(ctx, group_lines(ctx, INV)) & w.ne('')
    return reason(m, '재고 전표; 키워드: ' + w)


@scenario(id='D10', pack='D', name='연구비의 자산화·감소', old_id='R07-01, R07-02', groups=['무형자산', '경상연구개발비'],
          cond='① 차변 무형자산 + 대변 경상연구개발비·인건비·판관비·경비·매출원가·제조원가 ② 대변 경상연구개발비(음수 차변 포함)',
          follow_up='기술적 실현가능성 등 자산화 요건 검토. 정부과제 정산인지 자산 대체인지 구분')
def d10(ctx):
    src = ['경상연구개발비', '인건비', '판관비·경비', '매출원가·제조원가']
    m1 = has_group(ctx, 'debit', ['무형자산']) & has_group(ctx, 'credit', src)
    m2 = has_group(ctx, 'credit', ['경상연구개발비'])
    why = pd.Series('', index=ctx.vouchers.index)
    why[m1] = '자산화 — ' + side_text({'차변 포함': ['무형자산'], '대변 포함': src})
    why[m2] = why[m2].where(why[m2].eq(''), why[m2] + '; ') + '연구비 감소 — 대변 포함: 경상연구개발비'
    return reason(m1 | m2, why)


@scenario(id='D11', pack='D', name='투자자산 취득·처분·평가·손상', old_id='R13-03, R13-05', groups=['투자자산'],
          params=['min_amount_ratio', 'days_near_end'],
          cond='투자자산이 변동된 전표 중 전표금액 추출 하한 이상(결산일 전후 {days_near_end}일 이내는 사유에 표시)',
          follow_up='이사회 승인·평가보고서 확인. 손상징후와 가정 검토. 상대방이 특수관계자인지 확인')
def d11(ctx):
    m = any_line(ctx, group_lines(ctx, ['투자자산'])) & amount_at_least(ctx, ctx.min_amount)
    why = pd.Series('투자자산 변동', index=ctx.vouchers.index)
    near = near_period_end_both(ctx, ctx.p('days_near_end'))
    why[near] = why[near] + '; 결산일 전후'
    return reason(m, why)
