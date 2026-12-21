# -*- coding: utf-8 -*-
"""회사 위험 질문 12개 → 팩 등급 → 전표 우선순위 점수.

- 질문 답변: 예 / 아니오 / 모름. 답하지 않은 질문은 '모름'으로 본다(보수적).
- 팩 등급: 연결된 질문 중 '예'·'모름' 0개 → 낮음, 1개 → 보통, 2개 이상 → 높음. 팩 A는 최소 보통.
- 점수 = Σ(시나리오 가중치 × 팩 등급 가중치). 핵심 2·추가 1, 높음 3·보통 2·낮음 1.
"""
import pandas as pd

from jet.scenarios.base import CORE, group_lines, has_group, text_has

PACKS = {
    'A': '경영진 통제무력화·결산 분개', 'B': '수익인식·채권', 'C': '비용·부채 완전성', 'D': '자산 과대·평가',
    'E': '차입·유동성·자금', 'F': '특수관계자·대여금', 'G': '인건비·경비·환금성', 'H': '영업외·세무',
}
QUESTIONS = {
    'Q1': ('목표이익, 상장, 차입약정(재무비율) 때문에 이익 압박이 있는가', 'ABC'),
    'Q2': ('차입약정 위반 우려, 높은 부채비율, 유동성 부족이 있는가', 'EC'),
    'Q3': ('기말 매출 집중, 신규 대형 거래처, 수출·위탁 매출이 있는가', 'B'),
    'Q4': ('재고가 매출보다 빨리 늘었거나 평가손실 이슈가 있는가', 'D'),
    'Q5': ('당기 대규모 설비투자나 장기 체류 건설중인자산이 있는가', 'D'),
    'Q6': ('특수관계자·임원 대여금이나 거래가 있는가', 'F'),
    'Q7': ('현금 거래가 많거나 자금 업무분장이 미흡한가', 'EG'),
    'Q8': ('개발비 자산화나 투자자산·투자부동산이 있는가', 'DH'),
    'Q9': ('소송, 보증, 손실계약 등 충당부채 이슈가 있는가', 'C'),
    'Q10': ('한 사람이 입력과 승인을 모두 할 수 있거나 ERP 접근통제가 약한가', 'A'),
    'Q11': ('결산 때 수기 조정 분개가 많은가', 'A'),
    'Q12': ('세무조사, 보조금, 부가세 이슈가 있는가', 'H'),
}
ANSWERS = ['예', '아니오', '모름']
GRADE_W = {'높음': 3, '보통': 2, '낮음': 1}
TIER_W = {CORE: 2}          # 그 밖(추가) 1


def draft_answers(ctx) -> dict:
    """분개장에서 읽을 수 있는 질문만 '예' 초안과 근거 한 줄. {Q: (답, 근거)}."""
    ln, v = ctx.lines, ctx.vouchers
    out = {}

    def n_acct(groups):
        x = ln[ln['acct_group'].isin(groups)]
        return x['acct_name'].nunique(), x['amount'].sum()

    k, a = n_acct(['차입금'])
    if k:
        out['Q2'] = ('예', f'분개장에 차입금 계정 {k}개(거래액 {a:,.0f}원)')
    sales = ln['credit'].where(ln['acct_group'].eq('매출'), 0).groupby(ln['date'].dt.to_period('M')).sum()
    if len(sales) >= 3 and sales.iloc[:-1].mean() > 0 and sales.iloc[-1] >= 1.5 * sales.iloc[:-1].mean():
        out['Q3'] = ('예', f'마지막 달 매출 {sales.iloc[-1]:,.0f}원이 이전 월평균의 '
                           f'{sales.iloc[-1] / sales.iloc[:-1].mean():.1f}배')
    w = text_has(ctx, ctx.p('inventory_words'))
    inv = has_group(ctx, 'debit', ['재고자산']) | has_group(ctx, 'credit', ['재고자산'])
    if (inv & w.ne('')).any():
        out['Q4'] = ('예', f'재고 전표 중 평가·폐기 단어가 있는 전표 {(inv & w.ne("")).sum()}개')
    k, a = n_acct(['건설중인자산'])
    if k:
        out['Q5'] = ('예', f'건설중인자산 계정 {k}개(거래액 {a:,.0f}원)')
    k, _ = n_acct(['대여금·가지급금'])
    off = text_has(ctx, ctx.p('officer_words'), cols=('memo', 'vendor')).ne('').sum()
    if k or off:
        out['Q6'] = ('예', f'대여금·가지급금 계정 {k}개, 임원 단어가 있는 전표 {off}개')
    cash = ln['acct_name'].str.contains(r'^현금$|시재|소액현금', regex=True, na=False)
    if cash.any():
        out['Q7'] = ('예', f'현금(시재) 계정 라인 {cash.sum():,}개')
    k, _ = n_acct(['무형자산', '투자자산'])
    if k:
        out['Q8'] = ('예', f'무형자산·투자자산 계정 {k}개')
    k, _ = n_acct(['충당부채'])
    legal = text_has(ctx, ctx.p('legal_words')).ne('').sum()
    if legal:
        out['Q9'] = ('예', f'소송·배상 단어가 있는 전표 {legal}개(충당부채 계정 {k}개)')
    if 'entered_by' in ln.columns:
        by = ln.groupby('voucher_key')['entered_by'].first()
        top = by.value_counts(normalize=True)
        if len(top) and top.iloc[0] >= 0.7:
            out['Q10'] = ('예', f'입력자 {len(top)}명 중 1명이 전표의 {top.iloc[0]:.0%} 입력')
    if 'voucher_type' in ln.columns:
        closing = ln.loc[ln['voucher_type'].str.contains('결산|대체|수기', na=False), 'voucher_key'].nunique()
        if closing:
            out['Q11'] = ('예', f'결산·대체 유형 전표 {closing:,}개')
    tax = (text_has(ctx, ctx.p('tax_words')).ne('') | text_has(ctx, ctx.p('subsidy_words')).ne('')).sum()
    if tax:
        out['Q12'] = ('예', f'추징·보조금 단어가 있는 전표 {tax}개')
    return out


def pack_grades(answers: dict, overrides: dict = None) -> pd.DataFrame:
    """answers: {Q: '예'|'아니오'|'모름'}. overrides: {팩: (등급, 이유)}."""
    overrides = overrides or {}
    rows = []
    for p, name in PACKS.items():
        qs = [q for q, (_, packs) in QUESTIONS.items() if p in packs]
        risky = [q for q in qs if answers.get(q, '모름') in ('예', '모름')]
        grade = '낮음' if not risky else ('보통' if len(risky) == 1 else '높음')
        why = f'관련 질문 {", ".join(qs)} 중 예·모름 {len(risky)}개' + (f'({", ".join(risky)})' if risky else '')
        if p == 'A' and grade == '낮음':
            grade, why = '보통', why + ' — 팩 A는 최소 보통(통제무력화는 모든 회사에서 부정위험)'
        if p in overrides and overrides[p][0] in GRADE_W:
            grade, why = overrides[p][0], f'사용자 조정({grade}→{overrides[p][0]}): {overrides[p][1]}'
        rows.append({'팩': p, '이름': name, '등급': grade, '판단 근거': why})
    return pd.DataFrame(rows)


def score_vouchers(ctx, results: list, grades: pd.DataFrame, cap: int) -> pd.DataFrame:
    """추출 전표 1행 1전표 + 점수·우선검토."""
    gw = dict(zip(grades['팩'], grades['등급'].map(GRADE_W)))
    recs = []
    for r in results:
        if not len(r['hits']):
            continue
        sd = r['def']
        w = TIER_W.get(sd.tier, 1) * gw.get(sd.pack, 1)
        recs.append(pd.DataFrame({'voucher_key': r['hits'].index, 'sid': sd.id, 'w': w,
                                  'why': sd.id + ': ' + r['hits'].astype(str).values}))
    if not recs:
        return pd.DataFrame(columns=['전표키'])
    h = pd.concat(recs)
    g = h.groupby('voucher_key').agg(sids=('sid', lambda s: ', '.join(sorted(s))), n=('sid', 'size'),
                                     score=('w', 'sum'), why=('why', lambda s: ' | '.join(s)))
    v = ctx.vouchers.loc[g.index]
    out = pd.DataFrame({'전표키': g.index, '일자': v['date'].dt.date.values, '전표번호': v['voucher_no'].values,
                        '전표금액': v['amount'].values, '걸린 시나리오': g['sids'].values, '시나리오 수': g['n'].values,
                        '우선순위 점수': g['score'].values, '추출 사유': g['why'].values})
    out = out.sort_values(['우선순위 점수', '전표금액'], ascending=False).reset_index(drop=True)
    out.insert(7, '우선검토', ['우선검토' if i < cap else '' for i in range(len(out))])
    out['검토 결과'], out['검토자'], out['비고'] = '', '', ''
    return out
