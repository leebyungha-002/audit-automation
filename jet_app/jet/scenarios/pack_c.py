# -*- coding: utf-8 -*-
"""팩 C. 비용·부채 누락(과소계상)."""
import pandas as pd

from jet.scenarios.base import (EXTRA, amount_at_least, group_lines, has_group, lacks_group, near_period_end, reason,
                                scenario, side_text, text_has)

EXP = ['매출원가·제조원가', '판관비·경비', '인건비']
PROV = ['충당부채']


@scenario(id='C01', pack='C', name='비용의 이연', old_id='R05-01', groups=['선급금·비용'],
          cond='차변에 선급금·비용, 대변에 비용(매출원가·제조원가, 판관비·경비, 인건비)이 있는 전표',
          follow_up='계약기간으로 이연액 재계산. 당기 비용 여부 확인')
def c01(ctx):
    m = has_group(ctx, 'debit', ['선급금·비용']) & has_group(ctx, 'credit', EXP)
    return reason(m, side_text({'차변 포함': ['선급금·비용'], '대변 포함': EXP}))


@scenario(id='C02', pack='C', name='비용 취소·음수 비용', old_id='R05-02', params=['min_amount_ratio'],
          cond='비용(매출원가·제조원가, 판관비·경비, 인건비)이 대변에 있거나 차변이 음수이고 전표금액 추출 하한 이상',
          follow_up='원 비용 전표와 연결. 기말 취소는 채무 존재 여부 확인')
def c02(ctx):
    m = has_group(ctx, 'credit', EXP) & amount_at_least(ctx, ctx.min_amount)
    return reason(m, '대변 포함: ' + ', '.join(EXP) + '(음수 차변 포함)')


@scenario(id='C03', pack='C', name='채무 제거 상대계정 이상', old_id='R05-03', groups=['매입채무', '미지급금·비용'],
          params=['min_amount_ratio'],
          cond='차변에 매입채무·미지급금·비용이 있고, 대변에 현금예금·매입채무·미지급금·비용·예수금·부가세·차입금이 아닌 계정이 있으며 '
               '전표금액 추출 하한 이상',
          follow_up='채무면제·상계 근거 확인. 거래처 조회로 잔액 확인')
def c03(ctx):
    inc = ['매입채무', '미지급금·비용']
    ex = ['현금예금', '매입채무', '미지급금·비용', '예수금', '부가세', '차입금']
    m = has_group(ctx, 'debit', inc) & lacks_group(ctx, 'credit', ex) & amount_at_least(ctx, ctx.min_amount)
    return reason(m, side_text({'차변 포함': inc, '대변 제외': ex}))


@scenario(id='C05', pack='C', name='충당부채 환입', old_id='R08-01', groups=PROV,
          cond='차변에 충당부채, 대변에 비용(판관비·경비, 매출원가·제조원가, 인건비) 또는 영업외수익이 있는 전표',
          follow_up='환입 사유와 추정 변경 근거 확인. 경영진 편의 여부 평가')
def c05(ctx):
    inc = ['판관비·경비', '매출원가·제조원가', '인건비', '영업외수익']
    m = has_group(ctx, 'debit', PROV) & has_group(ctx, 'credit', inc)
    return reason(m, side_text({'차변 포함': PROV, '대변 포함': inc}))


@scenario(id='C06', pack='C', name='충당부채 사용 상대계정 이상', old_id='R08-02', groups=PROV,
          cond='차변에 충당부채가 있고, 대변에 현금예금·예수금·미지급금·비용·투자자산이 아닌 계정이 있는 전표',
          follow_up='설정 목적과 실제 사용이 일치하는지 확인')
def c06(ctx):
    ex = ['현금예금', '예수금', '미지급금·비용', '투자자산']
    m = has_group(ctx, 'debit', PROV) & lacks_group(ctx, 'credit', ex)
    return reason(m, side_text({'차변 포함': PROV, '대변 제외': ex}))


@scenario(id='C07', pack='C', name='기말 충당부채 설정', old_id='R08-03', groups=PROV, params=['days_near_end'],
          cond='결산일 이전 {days_near_end}일 이내, 대변에 충당부채가 있는 전표',
          follow_up='산출명세 재계산. 주요 가정을 외부자료·과거 실적과 비교')
def c07(ctx):
    m = near_period_end(ctx, ctx.p('days_near_end')) & has_group(ctx, 'credit', PROV)
    return reason(m, f'대변 포함: 충당부채; 결산일 전 {ctx.p("days_near_end")}일 이내')


@scenario(id='C08', pack='C', name='소송·배상·하자 관련 지출', old_id='R08-04', params=['legal_words'],
          cond='적요에 법적 의무 단어가 있는 전표',
          follow_up='변호사 조회와 대사. 추가 의무가 있으면 충당부채·주석 검토')
def c08(ctx):
    w = text_has(ctx, ctx.p('legal_words'))
    return reason(w.ne(''), '적요 키워드: ' + w)


@scenario(id='C09', pack='C', name='월별 비용 급감', tier=EXTRA, old_id='R05-07', params=['spike_ratio', 'min_amount_ratio'],
          cond='비용 계정(매출원가·제조원가, 판관비·경비, 인건비)의 월 순발생액이 월평균을 {spike_ratio}로 나눈 값보다 작고 '
               '월평균과의 차이가 추출 하한 이상인 달의 그 계정 전표',
          follow_up='누락된 정기 비용 확인. 다음 달 이월 계상 여부 확인')
def c09(ctx):
    ln = ctx.lines[group_lines(ctx, EXP)]
    if ln.empty:
        return pd.Series(dtype=object)
    months = pd.period_range(ctx.lines['date'].min(), ctx.lines['date'].max(), freq='M')
    acct = (ln['acct_code'] + ' ' + ln['acct_name']).str.strip()
    net = (ln['debit'] - ln['credit']).groupby([acct, ln['date'].dt.to_period('M')]).sum()
    tab = net.unstack(fill_value=0).reindex(columns=months, fill_value=0)
    mean = tab.mean(axis=1)
    low = tab.lt(mean / ctx.p('spike_ratio'), axis=0) & tab.rsub(mean, axis=0).ge(ctx.min_amount)
    flagged = low.stack()
    flagged = flagged[flagged]
    if flagged.empty:
        return pd.Series(dtype=object)
    out, empty = {}, []
    key = pd.Series(list(zip(acct, ln['date'].dt.to_period('M'))), index=ln.index)
    for (a, mth) in flagged.index:
        ks = ln.loc[key == (a, mth), 'voucher_key'].unique()
        txt = f'{a} {mth} 발생 {tab.loc[a, mth]:,.0f}원 (월평균 {mean[a]:,.0f}원)'
        if len(ks) == 0:
            empty.append(f'{a} {mth}')
        for k in ks:
            out[k] = out[k] + '; ' + txt if k in out else txt
    if empty:
        ctx.note('C09', '전표 없는 급감 월: ' + ', '.join(empty[:20]) + (' 외' if len(empty) > 20 else ''))
    return pd.Series(out, dtype=object)
