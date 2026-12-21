# -*- coding: utf-8 -*-
"""회사별 설정(profiles/<회사>.json) — 질문 답변, 파라미터 변경분, 계정그룹 수정분."""
import json
import os

from jet import config


def _path(company: str) -> str:
    return os.path.join(config.PROFILE_DIR, f'{company}.json')


def load(company: str) -> dict:
    p = _path(company)
    if not os.path.isfile(p):
        return {'answers': {}, 'params': {}, 'group_overrides': {}}
    with open(p, encoding='utf-8') as f:
        data = json.load(f)
    for k in ('answers', 'params', 'group_overrides'):
        data.setdefault(k, {})
    return data


def save(company: str, data: dict) -> str:
    os.makedirs(config.PROFILE_DIR, exist_ok=True)
    p = _path(company)
    with open(p, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2, default=str)
    return p
