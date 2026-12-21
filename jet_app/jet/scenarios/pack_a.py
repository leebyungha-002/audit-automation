# -*- coding: utf-8 -*-
"""팩 A. 경영진 통제무력화·결산 분개."""
import re

import pandas as pd

from jet.scenarios.base import (EXTRA, amount_at_least, has_group, has_pl, holiday, near_period_end, reason, scenario, text_has,
                                windows, won)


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


# ── 3단계 추가 ──

@scenario(id='A02', pack='A', name='마감 후 입력', old_id='R01-02', needs=['entered_at'], params=['close_date'],
          cond='전표일자는 결산일 이전이고 입력일시가 결산 마감 기준일({close_date}, 비우면 결산일+1개월 말) 이후인 전표',
          follow_up='입력 사유와 승인권자 확인. 감사 수정분개 목록과 대사')
def a02(ctx):
    close = ctx.p('close_date')
    close = pd.Timestamp(close) if close else ctx.period_end + pd.offsets.MonthEnd(1)
    ent = ctx.lines.groupby('voucher_key')['entered_at'].max().reindex(ctx.vouchers.index)
    m = (ctx.vouchers['date'] <= ctx.period_end) & (ent.dt.normalize() > close)
    return reason(m, '입력일 ' + ent.dt.strftime('%Y-%m-%d').fillna('') + f' > 마감 기준일 {close:%Y-%m-%d}')


@scenario(id='A04', pack='A', name='이례적 입력자', old_id='R01-04', needs=['entered_by'],
          params=['rare_count', 'officer_words'],
          cond='연간 입력 전표가 {rare_count}건 이하인 입력자 또는 입력자명에 임원 단어가 있는 전표(퇴사자 목록은 범위 제외)',
          follow_up='접근권한 부여 내역 확인. 본인에게 입력 경위 질문')
def a04(ctx):
    ln = ctx.lines[ctx.lines['entered_by'] != '']
    by = ln.groupby('voucher_key')['entered_by'].first().reindex(ctx.vouchers.index, fill_value='')
    cnt = by[by != ''].value_counts()
    rare = by.isin(cnt[cnt <= ctx.p('rare_count')].index)
    officer = by.str.contains('|'.join(map(re.escape, ctx.p('officer_words'))), na=False) & (by != '')
    why = pd.Series('', index=ctx.vouchers.index)
    why[rare] = '희소 입력자: ' + by[rare] + ' (' + by[rare].map(cnt).astype(str) + '건)'
    why[officer] = why[officer].where(why[officer].eq(''), why[officer] + '; ') + '임원 입력자: ' + by[officer]
    return reason(rare | officer, why)


def _combo(ctx):
    ln = ctx.lines[ctx.lines['amount'] != 0]
    g = ln['acct_group'].fillna('미분류')
    d = g[ln['debit'] > 0].groupby(ln['voucher_key']).agg(lambda s: '+'.join(sorted(set(s))))
    c = g[ln['credit'] > 0].groupby(ln['voucher_key']).agg(lambda s: '+'.join(sorted(set(s))))
    return (d.reindex(ctx.vouchers.index, fill_value='') + ' → ' + c.reindex(ctx.vouchers.index, fill_value=''))


@scenario(id='A08', pack='A', name='희귀 계정조합', tier=EXTRA, old_id='R01-09', params=['rare_count', 'min_amount_ratio'],
          cond='차변 계정그룹 → 대변 계정그룹 조합의 연간 전표 수가 {rare_count}건 이하이고 전표금액 추출 하한 이상',
          follow_up='거래 흐름을 설명받고 통상적인 회계처리와 비교')
def a08(ctx):
    combo = _combo(ctx)
    cnt = combo.value_counts()
    m = combo.map(cnt).le(ctx.p('rare_count')) & amount_at_least(ctx, ctx.min_amount)
    return reason(m, '희귀 조합(' + combo.map(cnt).astype(str) + '건): ' + combo)


@scenario(id='A10', pack='A', name='휴일·심야 분개', tier=EXTRA, old_id='R01-11',
          params=['work_start', 'work_end', 'min_amount_ratio'],
          cond='토·일·공휴일 전표일자이거나 입력시각이 {work_start}~{work_end} 밖이고 전표금액 추출 하한 이상'
               '(입력시각이 없으면 일자만 판단)',
          follow_up='교대근무 등 정상 사유를 먼저 제외. 나머지는 입력 경위 확인')
def a10(ctx):
    from jet.calendar_kr import holiday_note
    hol = holiday(ctx)
    why = pd.Series('', index=ctx.vouchers.index)
    why[hol] = '휴일 전표 ' + ctx.vouchers['date'][hol].dt.strftime('%Y-%m-%d (%a)')
    night = pd.Series(False, index=ctx.vouchers.index)
    if 'entered_at' in ctx.lines.columns:
        ent = ctx.lines.groupby('voucher_key')['entered_at'].min().reindex(ctx.vouchers.index)
        t = ent.dt.strftime('%H:%M')
        if (t.dropna() != '00:00').any():          # 시각 정보가 있을 때만
            night = ent.notna() & ((t < ctx.p('work_start')) | (t > ctx.p('work_end')))
            why[night] = why[night].where(why[night].eq(''), why[night] + '; ') + '입력시각 ' + t[night]
    ctx.note('A10', holiday_note())
    return reason((hol | night) & amount_at_least(ctx, ctx.min_amount), why)


SPEND = ['매출원가·제조원가', '인건비', '판관비·경비', '접대비·기부금', '경상연구개발비', '감가상각비', '대손상각비',
         '이자비용', '영업외비용', '유형자산', '건설중인자산', '무형자산', '선급금·비용', '대여금·가지급금', '재고자산']


@scenario(id='A13', pack='A', name='전결한도 직하 금액', params=['approval_limit', 'below_limit_repeat'],
          cond='지출 전표(차변에 비용·자산 취득·선급·대여)의 전표금액이 전결 한도({approval_limit})의 90% 이상 100% 미만이고, '
               '같은 거래처에 이런 전표가 {below_limit_repeat}건 이상(매출·수금 전표 제외)',
          follow_up='같은 거래의 분할 여부와 전결 회피 가능성 확인. 승인 문서 확인')
def a13(ctx):
    lim = ctx.p('approval_limit')
    a = ctx.vouchers['amount']
    m = (a >= lim * 0.9) & (a < lim) & has_group(ctx, 'debit', SPEND) & (ctx.vendor != '')
    cnt = ctx.vendor[m].value_counts()
    rep = m & ctx.vendor.map(cnt).ge(ctx.p('below_limit_repeat'))
    return reason(rep, f'전결 한도 {won(lim)}의 90~100% 미만 지출; 같은 거래처 ' + ctx.vendor + ' '
                  + ctx.vendor.map(cnt).fillna(0).astype(int).astype(str) + '건')


@scenario(id='A14', pack='A', name='중복 전표', params=['dup_days', 'min_amount_ratio'],
          cond='{dup_days}일 이내에 같은 거래처·금액·계정조합 전표가 2건 이상이고 전표금액 추출 하한 이상',
          follow_up='정기 거래를 먼저 제외. 나머지는 세금계산서 번호로 중복 확인')
def a14(ctx):
    ln = ctx.lines[ctx.lines['amount'] != 0]
    lab = ln['acct_code'].where(ln['acct_code'] != '', ln['acct_name'])
    d = lab[ln['debit'] > 0].groupby(ln['voucher_key']).agg(lambda s: '+'.join(sorted(set(s))))
    c = lab[ln['credit'] > 0].groupby(ln['voucher_key']).agg(lambda s: '+'.join(sorted(set(s))))
    v = ctx.vouchers.assign(vendor=ctx.vendor, sig=d.reindex(ctx.vouchers.index, fill_value='') + '>'
                            + c.reindex(ctx.vouchers.index, fill_value=''))
    v = v[(v['vendor'] != '') & (v['amount'] >= ctx.min_amount)]
    ev = pd.DataFrame({'key': v['vendor'] + '|' + v['sig'] + '|' + v['amount'].round(0).astype(str),
                       'date': v['date'], 'voucher_key': v.index})
    pair = windows(ev, ctx.p('dup_days'))
    keys = set(pair['voucher_key_a']) | set(pair['voucher_key_b'])
    m = pd.Series(ctx.vouchers.index.isin(keys), index=ctx.vouchers.index)
    return reason(m, f'{ctx.p("dup_days")}일 이내 같은 거래처·금액·계정조합 ' + ctx.vendor)
