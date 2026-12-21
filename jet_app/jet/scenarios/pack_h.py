# -*- coding: utf-8 -*-
"""팩 H. 영업외·세무·기타."""
import pandas as pd

from jet.scenarios.base import (EXTRA, NoAccount, amount_at_least, any_line, group_lines, has_group, has_pl,
                                lacks_group, near_period_end, reason, scenario, text_has)

NONOP = ['영업외수익', '영업외비용']


@scenario(id='H01', pack='H', name='비경상 영업외손익', old_id='R13-01', groups=NONOP, params=['min_amount_ratio'],
          cond='영업외수익·영업외비용 라인 금액 합계가 추출 하한 이상인 전표',
          follow_up='발생 원인과 분류 확인. 일회성 손익 공시 검토')
def h01(ctx):
    ln = ctx.lines
    amt = ln['amount'].where(group_lines(ctx, NONOP), 0).groupby(ln['voucher_key']).sum()
    amt = amt.reindex(ctx.vouchers.index, fill_value=0)
    return reason(amt >= ctx.min_amount, '영업외손익 ' + amt.map('{:,.0f}'.format) + '원')


@scenario(id='H02', pack='H', name='잡손익과 채권·채무 상계', old_id='R13-02', params=['misc_pl_min'],
          cond='잡이익·잡손실 라인 금액이 {misc_pl_min} 이상이고 채권·채무(매출채권, 매입채무, 미수금·수익, 미지급금·비용) '
               '라인이 함께 있는 전표(단수차이 등 소액 정리 제외)',
          follow_up='미대사 차이 은폐 여부 검토. 거래처별 잔액 대사')
def h02(ctx):
    misc = ctx.lines['acct_name'].str.contains(r'잡이익|잡손실|잡수익|잡손', regex=True, na=False)
    if not misc.any():
        raise NoAccount('분개장에 잡이익·잡손실 계정 없음')
    rel = ['매출채권', '매입채무', '미수금·수익', '미지급금·비용']
    big = misc & (ctx.lines['amount'] >= ctx.p('misc_pl_min'))
    amt = ctx.lines['amount'].where(big, 0).groupby(ctx.lines['voucher_key']).sum().reindex(ctx.vouchers.index, fill_value=0)
    m = any_line(ctx, big) & any_line(ctx, group_lines(ctx, rel))
    return reason(m, '잡손익 ' + amt.map('{:,.0f}'.format) + '원 + 채권·채무')


@scenario(id='H03', pack='H', name='보조금 수령', tier=EXTRA, old_id='R13-04', params=['subsidy_words'],
          cond='적요나 계정명에 보조금 단어가 있는 전표',
          follow_up='협약서로 자산·수익 관련 구분. 사용 제한과 반환의무 확인')
def h03(ctx):
    w = text_has(ctx, ctx.p('subsidy_words'), cols=('memo', 'acct_name'))
    return reason(w.ne(''), '키워드: ' + w)


@scenario(id='H04', pack='H', name='추징·가산세', old_id='R14-02', params=['tax_words'],
          cond='적요에 세금 추징 단어가 있는 전표',
          follow_up='통지서 확인. 전기 오류 여부와 추가 부담 가능성 검토')
def h04(ctx):
    w = text_has(ctx, ctx.p('tax_words'))
    return reason(w.ne(''), '적요 키워드: ' + w)


@scenario(id='H05', pack='H', name='법인세비용 상대계정 이상', old_id='R14-01', groups=['법인세'],
          cond='차변에 법인세가 있고, 대변에 현금예금·법인세·미지급금·비용이 아닌 계정이 있는 전표',
          follow_up='세무조정계산서와 대사')
def h05(ctx):
    ex = ['현금예금', '법인세', '미지급금·비용']
    m = has_group(ctx, 'debit', ['법인세']) & lacks_group(ctx, 'credit', ex)
    return reason(m, '차변 포함: 법인세 / 대변 제외: ' + ', '.join(ex))


@scenario(id='H06', pack='H', name='부가세·이연법인세 손익 상계', tier=EXTRA, old_id='R14-03, R14-04', groups=['부가세'],
          params=['min_amount_ratio', 'days_near_end'],
          cond='① 대변 부가세 + 차변 손익계정(불공제 등), 또는 차대 모두 부가세이면서 손익계정이 있는 정리 전표 중 전표금액 추출 하한 이상 '
               '② 결산일 이전 {days_near_end}일 이내 이연법인세 전표',
          follow_up='부가세 신고서와 대사. 불공제 세액 처리 확인. 일시적차이와 미래 과세소득 추정 검토')
def h06(ctx):
    ln = ctx.lines
    pl_debit = any_line(ctx, (ln['acct_class'] == '손익') & (ln['debit'] > 0))
    vat_c, vat_d = has_group(ctx, 'credit', ['부가세']), has_group(ctx, 'debit', ['부가세'])
    m1 = vat_c & (pl_debit | (vat_d & has_pl(ctx))) & amount_at_least(ctx, ctx.min_amount)
    dt = any_line(ctx, ln['acct_name'].str.contains('이연법인세', na=False))
    m2 = dt & near_period_end(ctx, ctx.p('days_near_end'))
    why = pd.Series('', index=ctx.vouchers.index)
    why[m1] = '부가세 손익 정리'
    why[m2] = why[m2].where(why[m2].eq(''), why[m2] + '; ') + '기말 이연법인세'
    return reason(m1 | m2, why)
