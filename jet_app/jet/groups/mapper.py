# -*- coding: utf-8 -*-
"""계정그룹 자동 배정. 규칙은 rules.yaml, 회사별 수정분은 프로필의 group_overrides."""
import os
import re

import pandas as pd
import yaml

RULES_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'rules.yaml')
UNKNOWN = '미상'
UNCLASSIFIED = '미분류'

# 기존 JET 테스트 B 계정그룹 29개(정의 순서) — 드롭다운·검증용
GROUPS = ['현금예금', '매출채권', '대손충당금', '미수금·수익', '선급금·비용', '대여금·가지급금', '재고자산',
          '투자자산', '유형자산', '건설중인자산', '감가상각누계액', '무형자산', '부가세', '매입채무', '미지급금·비용',
          '예수금', '선수금·수익', '가수금·임시계정', '차입금', '임대보증금', '충당부채', '자본', '매출',
          '매출원가·제조원가', '인건비', '판관비·경비', '접대비·기부금', '경상연구개발비', '감가상각비', '대손상각비',
          '영업외수익', '이자비용', '영업외비용', '법인세']
PL_GROUPS = {'매출', '매출원가·제조원가', '인건비', '판관비·경비', '접대비·기부금', '경상연구개발비', '감가상각비',
             '대손상각비', '영업외수익', '이자비용', '영업외비용'}


def load_rules(path: str = RULES_PATH) -> dict:
    with open(path, encoding='utf-8') as f:
        rules = yaml.safe_load(f)
    for r in rules['rules']:
        if r['group'] not in GROUPS:
            raise ValueError(f'rules.yaml: 정의되지 않은 계정그룹 {r["group"]}')
    return rules


def classify_code(code: str, ranges: list) -> tuple:
    """계정코드 → (대분류, 중분류). 숫자로만 된 코드(더존 5·7자리 등)의 앞 3자리로 판단.
    '12125-02-00'처럼 회사 자체 체계 코드는 더존 범위가 맞지 않으므로 '미상'으로 둔다(sejoong 사례)."""
    digits = str(code or '').strip()
    if not re.fullmatch(r'\d{3,}', digits):
        return UNKNOWN, UNKNOWN
    head = int(digits[:3])
    for lo, hi, big, mid in ranges:
        if lo <= head <= hi:
            return big, mid
    return UNKNOWN, UNKNOWN


def assign_one(code: str, name: str, rules: dict) -> dict:
    big, mid = classify_code(code, rules['code_ranges'])
    key = re.sub(r'\s+', '', str(name or ''))
    for r in rules['rules']:
        if 'name' in r and not re.search(r['name'], key):
            continue
        if 'mid' in r and (mid == UNKNOWN or not re.search(r['mid'], mid)):
            continue
        sure = True
        if 'class' in r:
            if big == UNKNOWN:
                if 'name' not in r:
                    continue                      # 대분류만 보는 규칙은 대분류를 알 때만
                sure = False                      # 대분류를 몰라 계정명만으로 배정
            elif big != r['class']:
                continue
        return {'대분류': big, '중분류': mid, '계정그룹': r['group'], '배정 근거': r['basis'],
                '신뢰도': '높음' if sure else '낮음'}
    return {'대분류': big, '중분류': mid, '계정그룹': UNCLASSIFIED, '배정 근거': '규칙 없음: 확인 필요',
            '신뢰도': '낮음'}


def account_table(lines: pd.DataFrame, overrides: dict = None, rules: dict = None) -> pd.DataFrame:
    """계정별 1행: 계정코드, 계정과목, 대분류, 중분류, 계정그룹, 배정 근거, 신뢰도, 당기 라인 수·전표 수(금액 0 제외)."""
    rules = rules or load_rules()
    overrides = overrides or {}
    # 라인·전표 수는 금액 0 라인(면세 부가세 0원 등)을 빼고 센다 — 기존 결과와 같은 기준
    live = lines.assign(_k=lines['voucher_key'].where(lines['amount'] != 0))
    acc = (live.groupby(['acct_code', 'acct_name'], dropna=False)
           .agg(라인수=('_k', 'count'), 전표수=('_k', 'nunique')).reset_index())
    rows = []
    for a in acc.itertuples(index=False):
        info = assign_one(a.acct_code, a.acct_name, rules)
        key = a.acct_code or a.acct_name
        if key in overrides:
            info.update({'계정그룹': overrides[key], '배정 근거': '사용자 지정(프로필)', '신뢰도': '높음'})
        rows.append({'계정코드': a.acct_code, '계정과목': a.acct_name, **info,
                     '당기 라인 수': a.라인수, '당기 전표 수': a.전표수})
    out = pd.DataFrame(rows)
    return out.sort_values(['계정코드', '계정과목']).reset_index(drop=True)


def attach_groups(lines: pd.DataFrame, accounts: pd.DataFrame) -> pd.DataFrame:
    """라인 테이블에 acct_group 열을 붙인다."""
    m = accounts.set_index(['계정코드', '계정과목'])['계정그룹']
    idx = pd.MultiIndex.from_arrays([lines['acct_code'], lines['acct_name']])
    out = lines.copy()
    out['acct_group'] = m.reindex(idx).to_numpy()
    return out
