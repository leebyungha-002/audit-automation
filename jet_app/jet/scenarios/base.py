# -*- coding: utf-8 -*-
"""시나리오 정의 도구 — 데코레이터, 실행 문맥(Context), 공통 헬퍼.

시나리오 하나 = 함수 하나. 함수는 Context를 받아 '전표키 → 추출 사유' Series를 돌려준다
(추출이 없으면 빈 Series). 차변·대변 조건은 같은 전표 안에서 함께 성립해야 한다.
"""
import re
from dataclasses import dataclass, field

import pandas as pd

from jet.groups.mapper import PL_GROUPS

REGISTRY = {}   # id → ScenarioDef
CORE, EXTRA = '핵심', '추가'


@dataclass
class ScenarioDef:
    id: str
    pack: str
    name: str
    tier: str
    func: object
    needs: list = field(default_factory=list)      # 표준 열 중 선택 열(entered_by 등)
    groups: list = field(default_factory=list)     # 이 중 하나도 분개장에 없으면 '해당계정 없음'
    params: list = field(default_factory=list)
    cond: str = ''
    follow_up: str = ''
    old_id: str = ''


def scenario(id, pack, name, tier=CORE, needs=None, groups=None, params=None, cond='', follow_up='', old_id=''):
    def deco(func):
        REGISTRY[id] = ScenarioDef(id, pack, name, tier, func, needs or [], groups or [], params or [],
                                   cond, follow_up, old_id)
        return func
    return deco


class Context:
    """시나리오가 쓰는 자료 묶음. lines: 표준 라인 테이블(acct_group 포함)."""

    def __init__(self, lines: pd.DataFrame, accounts: pd.DataFrame, params: dict, period_end):
        self.lines = lines
        self.accounts = accounts
        self.params = params
        self.period_end = pd.Timestamp(period_end)
        self.vouchers = (lines.groupby('voucher_key', sort=False)
                         .agg(date=('date', 'min'), voucher_no=('voucher_no', 'first'),
                              src_row=('src_row', 'min'), amount=('debit', 'sum')))
        big = accounts.set_index(['계정코드', '계정과목'])['대분류']
        idx = pd.MultiIndex.from_arrays([lines['acct_code'], lines['acct_name']])
        self.lines = lines.assign(acct_class=big.reindex(idx).to_numpy())

    def p(self, key):
        return self.params[key]

    @property
    def min_amount(self) -> float:
        return round(self.params['materiality'] * self.params['min_amount_ratio'])


# ── 헬퍼: 모두 전표키 index의 bool Series 또는 문자열 Series를 돌려준다 ──

def _side_mask(lines, side):
    return lines['debit'] > 0 if side == 'debit' else lines['credit'] > 0


def has_group(ctx, side, groups) -> pd.Series:
    """그 차대 쪽에 나열한 그룹 계정이 하나라도 있는 전표."""
    ln = ctx.lines
    m = _side_mask(ln, side) & ln['acct_group'].isin(groups)
    return m.groupby(ln['voucher_key']).any().reindex(ctx.vouchers.index, fill_value=False)


def lacks_group(ctx, side, groups) -> pd.Series:
    """그 차대 쪽에 나열한 그룹이 아닌 계정이 하나라도 있는 전표('제외' 조건)."""
    ln = ctx.lines
    m = _side_mask(ln, side) & ~ln['acct_group'].isin(groups)
    return m.groupby(ln['voucher_key']).any().reindex(ctx.vouchers.index, fill_value=False)


def has_pl(ctx) -> pd.Series:
    """손익계정(대분류 손익 또는 손익 그룹)이 포함된 전표."""
    ln = ctx.lines
    m = (ln['acct_class'] == '손익') | ln['acct_group'].isin(PL_GROUPS)
    return m.groupby(ln['voucher_key']).any().reindex(ctx.vouchers.index, fill_value=False)


def amount_at_least(ctx, limit) -> pd.Series:
    return ctx.vouchers['amount'] >= limit


def near_period_end(ctx, days) -> pd.Series:
    start = ctx.period_end - pd.Timedelta(days=days)
    d = ctx.vouchers['date']
    return (d >= start) & (d <= ctx.period_end)


def text_has(ctx, words, cols=('memo',), side=None) -> pd.Series:
    """전표 안 라인의 텍스트(cols)에 나온 단어들을 ', '로 이은 문자열. 없으면 ''."""
    ln = ctx.lines
    if side:
        ln = ln[_side_mask(ln, side)]
    text = ln[list(cols)].astype(str).agg(' '.join, axis=1)
    found = pd.Series('', index=ctx.vouchers.index)
    hits = {}
    for w in words:
        hit = ln.loc[text.str.contains(re.escape(w), na=False), 'voucher_key'].unique()
        for k in hit:
            hits.setdefault(k, []).append(w)
    if hits:
        found.loc[list(hits)] = [', '.join(v) for v in hits.values()]
    return found


def reason(mask: pd.Series, text) -> pd.Series:
    """bool mask가 True인 전표에 사유 문자열(고정 문자열 또는 전표별 Series)을 붙인다."""
    if isinstance(text, pd.Series):
        return text[mask[mask].index]
    return pd.Series(text, index=mask[mask].index, dtype=object)


def won(x) -> str:
    return f'{x:,.0f}원'
