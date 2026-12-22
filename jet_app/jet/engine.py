# -*- coding: utf-8 -*-
"""시나리오 실행. 결과 상태: 추출 / 추출 없음 / 자료 없음 / 해당계정 없음."""
import os

import pandas as pd
import yaml

from jet.scenarios import pack_a, pack_b, pack_c, pack_d, pack_e, pack_f, pack_g, pack_h  # noqa: F401 — 데코레이터 등록
from jet.scenarios.base import REGISTRY, Context, NoAccount

PARAMS_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'params.yaml')
STATUS_HIT, STATUS_NONE, STATUS_NODATA, STATUS_NOACCT = '추출', '추출 없음', '자료 없음', '해당계정 없음'
OPTIONAL_LABELS = {'entered_by': '입력자', 'entered_at': '입력일시', 'approved_by': '승인자', 'voucher_type': '전표유형'}


def load_params(overrides: dict = None) -> dict:
    with open(PARAMS_PATH, encoding='utf-8') as f:
        spec = yaml.safe_load(f)
    params = {k: v['value'] for k, v in spec.items()}
    params.update({k: v for k, v in (overrides or {}).items() if v is not None})
    return params


def param_spec() -> dict:
    with open(PARAMS_PATH, encoding='utf-8') as f:
        return yaml.safe_load(f)


def run_all(ctx: Context, ids: list = None) -> list:
    """시나리오별 결과 dict 목록: id, def, status, hits(전표키→사유 Series), note."""
    out = []
    present = set(ctx.lines['acct_group'].dropna())
    for sid in sorted(REGISTRY):
        if ids and sid not in ids:
            continue
        sd = REGISTRY[sid]
        miss = [OPTIONAL_LABELS.get(n, n) for n in sd.needs if n not in ctx.lines.columns]
        if miss:
            out.append({'id': sid, 'def': sd, 'status': STATUS_NODATA, 'hits': pd.Series(dtype=object),
                        'note': '필요 자료: ' + ', '.join(miss)})
            continue
        if sd.groups and not present.intersection(sd.groups):
            out.append({'id': sid, 'def': sd, 'status': STATUS_NOACCT, 'hits': pd.Series(dtype=object),
                        'note': f'분개장에 {", ".join(sd.groups)} 계정 없음'})
            continue
        try:
            hits = sd.func(ctx)
        except NoAccount as e:
            out.append({'id': sid, 'def': sd, 'status': STATUS_NOACCT, 'hits': pd.Series(dtype=object), 'note': str(e)})
            continue
        hits = hits[hits.index.isin(ctx.vouchers.index)]
        out.append({'id': sid, 'def': sd, 'status': STATUS_HIT if len(hits) else STATUS_NONE,
                    'hits': hits.astype(str), 'note': ctx.notes.get(sid, '')})
    return out


# 추출 하한 일괄 적용(2026-12-22 blue sky 결정): 하한이 없던 시나리오에도 전표금액 ≥ 추출 하한
# (전체 중요성 × 추출 하한 비율)을 적용해 검토 물량을 줄인다. 아래는 금액이 아니라 성격이 위험 신호라
# 예외로 금액과 무관하게 추출한다 — A13은 전결한도 바로 아래 금액을 찾는 시나리오라 하한을 걸면 0건.
FLOOR_EXEMPT_PACKS = {'F': '특수관계자·임원 거래', 'G': '급여·접대비·환금성 물품'}
FLOOR_EXEMPT_IDS = {'A13': '전결한도 직하 금액(하한보다 작은 금액이 대상)'}


def floor_exempt_reason(sd) -> str:
    if sd.id in FLOOR_EXEMPT_IDS:
        return FLOOR_EXEMPT_IDS[sd.id]
    return FLOOR_EXEMPT_PACKS.get(sd.pack, '')


def apply_floor_all(ctx: Context, results: list) -> int:
    """하한 미만 전표를 결과에서 뺀다. 원래 결과는 r['hits_before_floor']에 남긴다(회귀 비교용).
    시나리오마다 r['floor_excluded'](뺀 전표 수)를 기록하고, 뺀 전표 수 합계를 돌려준다."""
    amt = ctx.vouchers['amount']
    total = 0
    for r in results:
        r['hits_before_floor'] = r['hits']
        r['floor_excluded'] = 0
        if not len(r['hits']) or floor_exempt_reason(r['def']):
            continue
        keep = amt.reindex(r['hits'].index).fillna(0) >= ctx.min_amount
        n = int((~keep).sum())
        if not n:
            continue
        r['hits'] = r['hits'][keep.values]
        r['floor_excluded'] = n
        total += n
        if not len(r['hits']) and r['status'] == STATUS_HIT:
            r['status'] = STATUS_NONE
        r['note'] = '; '.join(x for x in (r['note'], f'추출 하한 미만 {n:,}건 제외') if x)
    return total


def summary_table(ctx: Context, results: list) -> pd.DataFrame:
    rows = []
    for r in results:
        sd, hits = r['def'], r['hits']
        rows.append({'ID': r['id'], '팩': sd.pack, '시나리오': sd.name, '구분': sd.tier, '결과': r['status'],
                     '전표 수': len(hits), '금액': ctx.vouchers.loc[hits.index, 'amount'].sum() if len(hits) else 0,
                     '하한 미만 제외': r.get('floor_excluded', 0), '기존ID': sd.old_id, '비고': r['note']})
    return pd.DataFrame(rows)


# 범위에서 뺀 시나리오(2026-12-21 결정) — 요약 시트에 사유와 함께 남긴다
EXCLUDED = {
    'A03': ('수기·비경상 분개', '수기·자동 구분 열이 분개장에 없음'),
    'A09': ('라운드 금액', '기존 journal_analyzer 10번(라운드넘버)과 중복'),
    'A11': ('입력자와 승인자 동일', '승인자 열이 분개장에 없음'),
    'A12': ('미래 일자 전표', '분개장 추출일 별도 확인 필요'),
    'A15': ('재무제표 직접 조정', '시산표·재무제표 조정명세 별도 자료 필요'),
    'B03': ('기말 후 매출 취소·반품', '결산 후 분개장 필요'),
    'C04': ('기말 후 지급·비용', '결산 후 분개장 필요'),
    'C10': ('기말 원가 이연·부채 누락 징후', '계정별원장 잔액 필요'),
    'D05': ('감가상각 중단 징후', '계정별원장 잔액 필요'),
    'D12': ('비정상 잔액 부호', '계정별원장 잔액 필요'),
    'E06': ('기말 윈도드레싱', '결산 후 분개장 필요'),
    'E12': ('가수금·가지급금 장기 체류', '계정별원장 잔액 필요'),
    'E13': ('임직원 계좌 일치', '임직원 계좌 목록 별도 자료 필요'),
    'F01': ('특수관계자 거래', '기존 journal_analyzer 11번(특수관계자)과 중복'),
    'F07': ('대여금 이자 미계상', '계정별원장 잔액 필요'),
    'G04': ('법인카드 휴일 사용', '카드사 사용내역 별도 자료 필요'),
    'I01~I04': ('이익조정 패턴(팩 I)', '계정별원장 기반 분석'),
}


class _Fmt(dict):
    def __missing__(self, k):
        return '{' + k + '}'


def cond_text(sd, params: dict) -> str:
    """추출 조건 문구의 {파라미터}를 실제 값으로 채운다."""
    vals = _Fmt()
    for k, v in params.items():
        vals[k] = f'{v:,.0f}원' if isinstance(v, (int, float)) and v >= 10000 else (', '.join(v) if isinstance(v, list) else v)
    return sd.cond.format_map(vals)
