# -*- coding: utf-8 -*-
"""팩 B. 매출·채권."""
import pandas as pd

from jet.scenarios.base import (EXTRA, amount_at_least, any_line, group_lines, has_group, lacks_group, near_period_end,
                                reason, scenario, side_amount, side_text)

SALES, AR = ['매출'], ['매출채권']


@scenario(id='B01', pack='B', name='매출 상대계정 이상', old_id='R02-01', groups=SALES,
          cond='대변에 매출이 있고, 차변에 매출채권·현금예금·선수금·수익·부가세·미수금·수익이 아닌 계정이 있는 전표',
          follow_up='계약서·출고증·세금계산서 대사. 실제 매출인지 확인')
def b01(ctx):
    ex = ['매출채권', '현금예금', '선수금·수익', '부가세', '미수금·수익']
    m = has_group(ctx, 'credit', SALES) & lacks_group(ctx, 'debit', ex)
    return reason(m, side_text({'대변 포함': SALES, '차변 제외': ex}))


@scenario(id='B02', pack='B', name='기말 집중 매출', old_id='R02-02', groups=SALES,
          params=['days_near_end', 'min_amount_ratio'],
          cond='결산일 이전 {days_near_end}일 이내, 대변에 매출이 있고 전표금액 추출 하한 이상',
          follow_up='출고·인수증 날짜로 통제 이전 시점 확인. 거래처 조회')
def b02(ctx):
    m = near_period_end(ctx, ctx.p('days_near_end')) & has_group(ctx, 'credit', SALES) & amount_at_least(ctx, ctx.min_amount)
    return reason(m, f'대변 포함: 매출; 결산일 전 {ctx.p("days_near_end")}일 이내')


@scenario(id='B04', pack='B', name='연중 매출 차감', old_id='R02-04', groups=SALES, params=['min_amount_ratio'],
          cond='매출이 차변에 기록되거나 매출 대변이 음수인 전표 중 전표금액 추출 하한 이상',
          follow_up='반품·에누리·오류 정정 구분. 원 매출과 연결해 확인')
def b04(ctx):
    m = has_group(ctx, 'debit', SALES) & amount_at_least(ctx, ctx.min_amount)
    return reason(m, '차변 포함: 매출(음수 대변 포함)')


@scenario(id='B05', pack='B', name='채권 회수 상대계정 이상', old_id='R02-05', groups=AR,
          cond='대변에 매출채권이 있고, 차변에 현금예금·매출채권·부가세·영업외비용이 아닌 계정이 있는 전표',
          follow_up='입금증 또는 상계합의서 확인. 가공매출 정리 가능성 검토')
def b05(ctx):
    ex = ['현금예금', '매출채권', '부가세', '영업외비용']
    m = has_group(ctx, 'credit', AR) & lacks_group(ctx, 'debit', ex)
    return reason(m, side_text({'대변 포함': AR, '차변 제외': ex}))


@scenario(id='B06', pack='B', name='매출채권 직접 제거·타계정 재분류', old_id='R03-01, R03-02', groups=AR,
          cond='대변에 매출채권이 있고, 차변에 비용(대손상각비·판관비·경비·영업외비용) 또는 '
               '다른 자산(대여금·가지급금, 미수금·수익, 투자자산, 선급금·비용)이 있는 전표',
          follow_up='부도·합의 증빙 또는 약정서 확인. 연체채권 은폐와 충당금 누락 여부 검토')
def b06(ctx):
    cost = ['대손상각비', '판관비·경비', '영업외비용']
    other = ['대여금·가지급금', '미수금·수익', '투자자산', '선급금·비용']
    ar = has_group(ctx, 'credit', AR)
    m1, m2 = ar & has_group(ctx, 'debit', cost), ar & has_group(ctx, 'debit', other)
    why = pd.Series('', index=ctx.vouchers.index)
    why[m1] = '직접 제거 — ' + side_text({'대변 포함': AR, '차변 포함': cost})
    why[m2] = why[m2].where(why[m2].eq(''), why[m2] + '; ') + '재분류 — ' + side_text({'대변 포함': AR, '차변 포함': other})
    return reason(m1 | m2, why)


@scenario(id='B07', pack='B', name='충당금 설정·환입', old_id='R03-03', groups=['대손충당금', '대손상각비'],
          params=['min_amount_ratio'],
          cond='대손충당금 또는 대손상각비가 변동된 전표 중 전표금액 추출 하한 이상',
          follow_up='연령분석 재계산. 설정률 변경 근거와 전기 추정의 실제 결과 비교')
def b07(ctx):
    m = any_line(ctx, group_lines(ctx, ['대손충당금', '대손상각비'])) & amount_at_least(ctx, ctx.min_amount)
    return reason(m, '대손충당금·대손상각비 변동')


def _sales_vouchers(ctx):
    return has_group(ctx, 'credit', SALES)


@scenario(id='B08', pack='B', name='신규·일회성 거래처 매출', tier=EXTRA, old_id='R02-06', groups=SALES,
          params=['min_amount_ratio'],
          cond='당기 매출 전표가 1건뿐인 거래처의 매출 중 전표금액 추출 하한 이상(전기 거래 비교는 하지 않음)',
          follow_up='사업자 실재와 특수관계 여부 확인. 기말 후 회수 확인')
def b08(ctx):
    s = _sales_vouchers(ctx) & (ctx.vendor != '')
    cnt = ctx.vendor[s].value_counts()
    m = s & ctx.vendor.map(cnt).eq(1) & amount_at_least(ctx, ctx.min_amount)
    return reason(m, '당기 매출 1회 거래처: ' + ctx.vendor)


@scenario(id='B09', pack='B', name='선수금의 매출 대체', tier=EXTRA, old_id='R02-07', groups=['선수금·수익'],
          cond='차변에 선수금·수익, 대변에 매출이 있는 전표',
          follow_up='수행의무 이행 시점의 증빙 확인')
def b09(ctx):
    m = has_group(ctx, 'debit', ['선수금·수익']) & has_group(ctx, 'credit', SALES)
    return reason(m, side_text({'차변 포함': ['선수금·수익'], '대변 포함': SALES}))


@scenario(id='B10', pack='B', name='월별 매출 급증', tier=EXTRA, old_id='R02-08', groups=SALES,
          params=['spike_ratio', 'min_amount_ratio'],
          cond='거래처별 월 매출이 그 거래처 월평균(매출이 있는 달, 3개월 이상 거래처)의 {spike_ratio}배 이상이고 '
               '추출 하한 이상인 달의 매출 전표',
          follow_up='계약·물량 변동 근거 확인. 다음 달 취소 여부 확인')
def b10(ctx):
    amt = side_amount(ctx, group_lines(ctx, SALES), 'credit')
    v = pd.DataFrame({'vendor': ctx.vendor, 'month': ctx.vouchers['date'].dt.to_period('M'), 'amt': amt})
    v = v[(v['amt'] > 0) & (v['vendor'] != '')]
    mon = v.groupby(['vendor', 'month'])['amt'].sum()
    stat = mon.groupby(level=0).agg(['mean', 'size'])
    j = mon.to_frame('sum').join(stat, on='vendor')
    spike = j[(j['size'] >= 3) & (j['sum'] >= ctx.p('spike_ratio') * j['mean']) & (j['sum'] >= ctx.min_amount)]
    if spike.empty:
        return pd.Series(dtype=object)
    hit = v.join(spike, on=['vendor', 'month'], how='inner')
    return (hit['vendor'] + ' ' + hit['month'].astype(str) + ' 매출 ' + hit['sum'].map('{:,.0f}'.format)
            + '원 (월평균 ' + hit['mean'].map('{:,.0f}'.format) + '원의 ' + (hit['sum'] / hit['mean']).round(1).astype(str) + '배)')


@scenario(id='B11', pack='B', name='매출처·매입처 동일', tier=EXTRA, old_id='R02-09', groups=SALES,
          params=['min_amount_ratio', 'two_way_ratio', 'two_way_top'],
          cond='같은 거래처에 매출 전표와 매입 전표(대변 매입채무, 또는 대변 미지급금·비용이면서 차변 재고·원가)가 모두 있고, '
               '각각 합계가 추출 하한 이상이며 작은 쪽이 큰 쪽의 {two_way_ratio} 이상인 거래처의 '
               '매출·매입 각각 금액 상위 {two_way_top}건',
          follow_up='순환거래와 본인·대리인 판단 검토. 물류 증빙 확인')
def b11(ctx):
    sales = _sales_vouchers(ctx)
    buy = (has_group(ctx, 'credit', ['매입채무']) | (has_group(ctx, 'credit', ['미지급금·비용'])
                                                     & has_group(ctx, 'debit', ['재고자산', '매출원가·제조원가']))) & ~sales
    a, vend = ctx.vouchers['amount'], ctx.vendor
    s_tot = a[sales & (vend != '')].groupby(vend).sum()
    b_tot = a[buy & (vend != '')].groupby(vend).sum()
    tot = pd.concat([s_tot.rename('s'), b_tot.rename('b')], axis=1).dropna()
    tot = tot[(tot.min(axis=1) >= ctx.min_amount) & (tot.min(axis=1) >= ctx.p('two_way_ratio') * tot.max(axis=1))]
    if tot.empty:
        return pd.Series(dtype=object)
    top = ctx.p('two_way_top')
    pick = []
    for side, mask in (('매출', sales), ('매입', buy)):
        x = pd.DataFrame({'vendor': vend[mask], 'amount': a[mask]})
        x = x[x['vendor'].isin(tot.index)].sort_values('amount', ascending=False).groupby('vendor').head(top)
        pick.append(x.assign(side=side))
    x = pd.concat(pick)
    return (x['side'] + ' 상위 — 매출·매입 동시 거래처 ' + x['vendor'] + ' (매출 ' + x['vendor'].map(tot['s']).map('{:,.0f}'.format)
            + ' / 매입 ' + x['vendor'].map(tot['b']).map('{:,.0f}'.format) + ')')


@scenario(id='B12', pack='B', name='채권·채무 상계', tier=EXTRA, old_id='R03-04', groups=AR,
          cond='대변에 매출채권, 차변에 매입채무·미지급금·비용이 있는 전표',
          follow_up='상계합의서 확인. 거래 상대방이 같은지 확인')
def b12(ctx):
    m = has_group(ctx, 'credit', AR) & has_group(ctx, 'debit', ['매입채무', '미지급금·비용'])
    return reason(m, side_text({'차변 포함': ['매입채무', '미지급금·비용'], '대변 포함': AR}))
