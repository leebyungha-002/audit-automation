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


def summary_table(ctx: Context, results: list) -> pd.DataFrame:
    rows = []
    for r in results:
        sd, hits = r['def'], r['hits']
        rows.append({'ID': r['id'], '팩': sd.pack, '시나리오': sd.name, '구분': sd.tier, '결과': r['status'],
                     '전표 수': len(hits), '금액': ctx.vouchers.loc[hits.index, 'amount'].sum() if len(hits) else 0,
                     '기존ID': sd.old_id, '비고': r['note']})
    return pd.DataFrame(rows)
