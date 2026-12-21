# -*- coding: utf-8 -*-
"""팩 A. 경영진 통제무력화·결산 분개."""
import pandas as pd

from jet.scenarios.base import (amount_at_least, has_pl, near_period_end, reason, scenario, text_has, won)


@scenario(id='A01', pack='A', name='기말 고액 손익 분개', old_id='R01-01',
          params=['days_near_end', 'min_amount_ratio'],
          cond='결산일 이전 {days_near_end}일 이내, 전표금액 추출 하한 이상이며 손익계정이 포함된 전표',
          follow_up='증빙과 승인 확인. 거래 실질과 귀속기간 검토. 이익에 미친 영향 집계')
def a01(ctx):
    days = ctx.p('days_near_end')
    m = near_period_end(ctx, days) & amount_at_least(ctx, ctx.min_amount) & has_pl(ctx)
    start = ctx.period_end - pd.Timedelta(days=days)
    return reason(m, f'손익계정 포함; {start:%Y-%m-%d}~{ctx.period_end:%Y-%m-%d}; 전표금액 {won(ctx.min_amount)} 이상')


@scenario(id='A05', pack='A', name='적요 키워드·부실 적요', old_id='R01-06',
          params=['adjust_words', 'short_memo_len', 'min_amount_ratio'],
          cond='적요에 정정·조정 단어가 있거나 적요 길이가 {short_memo_len}자 이하이고, 전표금액 추출 하한 이상',
          follow_up='원 분개와 정정 분개를 짝지어 확인. 설명이 부족하면 작성자에게 질문')
def a05(ctx):
    words = text_has(ctx, ctx.p('adjust_words'))
    ln = ctx.lines
    short = ln['memo'].str.replace(r'\s+', '', regex=True).str.len() <= ctx.p('short_memo_len')
    short_v = short.groupby(ln['voucher_key']).any().reindex(ctx.vouchers.index, fill_value=False)
    m = (words.ne('') | short_v) & amount_at_least(ctx, ctx.min_amount)
    why = pd.Series('', index=ctx.vouchers.index)
    why[words.ne('')] = '적요 키워드: ' + words[words.ne('')]
    why[short_v] = why[short_v].where(why[short_v].eq(''), why[short_v] + '; ') + f'적요 {ctx.p("short_memo_len")}자 이하'
    return reason(m, why)


@scenario(id='A06', pack='A', name='희소 계정 사용', old_id='R01-07', params=['rare_count'],
          cond='연간 사용 전표 수가 {rare_count}건 이하인 계정이 포함된 전표',
          follow_up='계정 사용 목적 확인. 적정 계정으로 분류됐는지 검토')
def a06(ctx):
    ln = ctx.lines[ctx.lines['amount'] != 0]
    acct = ln['acct_code'].where(ln['acct_code'] != '', ln['acct_name'])
    label = (ln['acct_code'] + ' ' + ln['acct_name']).str.strip()
    use = ln.groupby(acct)['voucher_key'].nunique()
    rare = set(use[use <= ctx.p('rare_count')].index)
    hit = ln[acct.isin(rare)]
    if hit.empty:
        return pd.Series(dtype=object)
    names = label[hit.index].groupby(hit['voucher_key']).agg(lambda s: ', '.join(dict.fromkeys(s)))
    return '희소 계정: ' + names


@scenario(id='A07', pack='A', name='역분개·음수 분개', old_id='R01-08', params=['link_days'],
          cond='금액이 음수인 라인이 있거나, 같은 거래처(거래처 있는 라인)·계정·금액의 손익계정이 {link_days}일 이내에 차변과 대변에 반대로 기록된 전표',
          follow_up='취소 사유 확인. 기말 계상 후 기초 취소 패턴이면 기간귀속 검토')
def a07(ctx):
    ln = ctx.lines
    neg = ln['is_negative'].groupby(ln['voucher_key']).any().reindex(ctx.vouchers.index, fill_value=False)
    # 거래처가 빈 라인끼리는 '같은 거래처'로 보지 않는다(결산 원가대체 등이 대량으로 짝지어짐 — 기존 결과와 같은 기준)
    pl = ln[(ln['acct_class'] == '손익') & (ln['amount'] != 0) & (ln['vendor'] != '')]
    cols = ['voucher_key', 'date', 'acct_code', 'acct_name', 'vendor']
    dr = pl.loc[pl['debit'] > 0, cols + ['debit']].rename(columns={'debit': 'amt'})
    cr = pl.loc[pl['credit'] > 0, cols + ['credit']].rename(columns={'credit': 'amt'})
    pair = dr.merge(cr, on=['acct_code', 'acct_name', 'vendor', 'amt'], suffixes=('_d', '_c'))
    pair = pair[(pair['voucher_key_d'] != pair['voucher_key_c'])
                & ((pair['date_d'] - pair['date_c']).abs() <= pd.Timedelta(days=ctx.p('link_days')))]
    paired = set(pair['voucher_key_d']) | set(pair['voucher_key_c'])
    rev = pd.Series(ctx.vouchers.index.isin(paired), index=ctx.vouchers.index)
    why = pd.Series('', index=ctx.vouchers.index)
    why[neg] = '음수 금액 라인'
    why[rev] = why[rev].where(why[rev].eq(''), why[rev] + '; ') + '손익계정 반대 기록 쌍'
    return reason(neg | rev, why)
