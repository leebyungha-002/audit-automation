# -*- coding: utf-8 -*-
"""경로 설정. 모든 경로는 이 파일 위치 기준 절대경로로 만든다."""
import os

APP_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))      # jet_app/
REPO_DIR = os.path.dirname(APP_DIR)                                         # audit-automation/
ENGINE_ROOT = os.path.join(REPO_DIR, 'journal_analyzer')                    # 기존 엔진·회사폴더 루트
OUTPUT_DIR = os.path.join(APP_DIR, 'output')                                # 결과 (회사별 하위폴더)
PROFILE_DIR = os.path.join(APP_DIR, 'profiles')                             # 회사별 설정 json
CONFIG_DIR = os.path.join(APP_DIR, 'config')                                # 공휴일표 등


def company_output_dir(company: str) -> str:
    path = os.path.join(OUTPUT_DIR, company)
    os.makedirs(path, exist_ok=True)
    return path
