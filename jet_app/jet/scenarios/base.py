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


class NoAccount(Exception):
    """시나리오가 찾는 계정(예: 현금 시재, 잡손익)이 분개장에 없을 때 — 결과 상태 '해당계정 없음'."""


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
        self.notes = {}          # 시나리오 id → 결과 비고(전표로 표시할 수 없는 발견사항 등)
        self._vendor = None

    def note(self, sid, text):
        self.notes[sid] = text

    @property
    def vendor(self) -> pd.Series:
        """전표 대표 거래처: 첫 번째로 나오는 빈칸 아닌 거래처(없으면 '')."""
        if self._vendor is None:
            ln = self.lines[self.lines['vendor'] != '']
            self._vendor = (ln.groupby('voucher_key')['vendor'].first()
                            .reindex(self.vouchers.index, fill_value=''))
        return self._vendor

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


def vendor_of(ctx, line_mask) -> pd.Series:
    """mask 라인 중 첫 번째 빈칸 아닌 거래처(전표별). 없으면 전표 대표 거래처."""
    ln = ctx.lines[line_mask & (ctx.lines['vendor'] != '')]
    v = ln.groupby('voucher_key')['vendor'].first().reindex(ctx.vouchers.index)
    return v.fillna(ctx.vendor)


def any_line(ctx, mask) -> pd.Series:
    """라인 mask가 하나라도 True인 전표."""
    return mask.groupby(ctx.lines['voucher_key']).any().reindex(ctx.vouchers.index, fill_value=False)


def group_lines(ctx, groups, side=None) -> pd.Series:
    """나열한 그룹 라인 mask(side 지정 시 그 차대 쪽만)."""
    m = ctx.lines['acct_group'].isin(groups)
    return m & _side_mask(ctx.lines, side) if side else m


def side_amount(ctx, line_mask, side) -> pd.Series:
    """mask 라인의 전표별 차변(또는 대변) 금액 합계."""
    col = 'debit' if side == 'debit' else 'credit'
    ln = ctx.lines
    return ln[col].where(line_mask, 0).groupby(ln['voucher_key']).sum().reindex(ctx.vouchers.index, fill_value=0)


def near_period_end_both(ctx, days) -> pd.Series:
    """결산일 전후 days일 이내."""
    d = ctx.vouchers['date']
    return (d >= ctx.period_end - pd.Timedelta(days=days)) & (d <= ctx.period_end + pd.Timedelta(days=days))


def holiday(ctx) -> pd.Series:
    from jet.calendar_kr import is_holiday
    return is_holiday(ctx.vouchers['date'])


def side_text(groups_side: dict) -> str:
    """{'차변 포함': [...], '대변 제외': [...]} → '차변 포함: a, b / 대변 제외: c'."""
    return ' / '.join(f'{k}: {", ".join(v)}' for k, v in groups_side.items())


def windows(events: pd.DataFrame, days: int) -> pd.DataFrame:
    """같은 key 안에서 날짜 간격 days일 이내인 사건 쌍(i<j). events: key, date, voucher_key 열.
    반환: voucher_key_a, voucher_key_b, date_a, date_b (+ 나머지 열 _a/_b)."""
    if events.empty:
        return pd.DataFrame(columns=['voucher_key_a', 'voucher_key_b'])
    e = events.reset_index(drop=True).assign(_i=lambda x: range(len(x)))
    pair = e.merge(e, on='key', suffixes=('_a', '_b'))
    pair = pair[(pair['_i_a'] < pair['_i_b']) & (pair['voucher_key_a'] != pair['voucher_key_b'])
                & ((pair['date_a'] - pair['date_b']).abs() <= pd.Timedelta(days=days))]
    return pair


def split_hits(ctx, payments: pd.DataFrame, days: int, limit: float) -> pd.Series:
    """분할 지급·분할 사용: 같은 key(거래처)에서 days일 이내 2건 이상이 각각 limit 미만, 합계 limit 이상.
    payments: key, date, voucher_key, amt. 반환: 전표키 → 사유."""
    small = payments[(payments['amt'] < limit) & (payments['key'] != '')].sort_values('date')
    out = {}
    for key, g in small.groupby('key'):
        if len(g) < 2:
            continue
        d, a, k = g['date'].to_numpy(), g['amt'].to_numpy(), g['voucher_key'].to_numpy()
        lo = 0
        for hi in range(len(g)):
            while d[hi] - d[lo] > pd.Timedelta(days=days).to_timedelta64():
                lo += 1
            if hi - lo >= 1 and a[lo:hi + 1].sum() >= limit:
                for j in range(lo, hi + 1):
                    out[k[j]] = f'분할: {key} {days}일 이내 {hi - lo + 1}건 합계 {a[lo:hi + 1].sum():,.0f}원'
    return pd.Series(out, dtype=object)
