# -*- coding: utf-8 -*-
"""회사폴더 탐색 — journal_analyzer 아래에서 분개장이 있는 회사를 찾는다(읽기만 함)."""
import glob
import os
from datetime import datetime

from jet import config

# 기존 엔진(load_data)이 분개장 로드에서 제외하는 파일 — 같은 기준으로 표시한다
_ENGINE_SKIP = ('계정별원장', '매핑', '명세', '거래처별')


def _journal_files(folder: str) -> list:
    if not os.path.isdir(folder):
        return []
    out = []
    for f in sorted(os.listdir(folder)):
        if f.startswith('~$') or not f.lower().endswith(('.xlsx', '.csv')):
            continue
        if any(k in f for k in _ENGINE_SKIP):
            continue
        out.append(f)
    return out


def list_companies(root: str = None) -> list:
    """회사별 정보 목록. data/current에 분개장이 있는 폴더만 회사로 본다."""
    root = root or config.ENGINE_ROOT
    rows = []
    for name in sorted(os.listdir(root)):
        comp_dir = os.path.join(root, name)
        if not os.path.isdir(comp_dir) or name.startswith(('_', '.')):
            continue
        current = os.path.join(comp_dir, 'data', 'current')
        files = _journal_files(current)
        if not files:
            continue
        ledgers = [f for f in os.listdir(current) if '계정별원장' in f and not f.startswith('~$')]
        results = glob.glob(os.path.join(config.OUTPUT_DIR, name, '*.xlsx'))
        last = max(results, key=os.path.getmtime) if results else None
        rows.append({
            '회사': name,
            '당기 분개장': ', '.join(files),
            '계정별원장': len(ledgers),
            '전처리 py': 'preprocess.py' if os.path.isfile(os.path.join(comp_dir, 'preprocess.py')) else '없음',
            '변환 py': 'convert_journal.py' if os.path.isfile(os.path.join(comp_dir, 'convert_journal.py')) else '',
            '마지막 실행': (datetime.fromtimestamp(os.path.getmtime(last)).strftime('%Y-%m-%d %H:%M')
                       if last else ''),
        })
    return rows
