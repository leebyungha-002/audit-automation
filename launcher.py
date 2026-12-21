#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
감사 자동화 런처 — 도구 선택 및 실행 GUI
"""

import sys
import os
import re
import time
from pathlib import Path
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QListWidget, QListWidgetItem, QLabel, QComboBox, QPushButton,
    QTextEdit, QGroupBox, QSplitter, QFrame, QSizePolicy, QLineEdit,
    QCheckBox, QProgressBar,
)
from PyQt6.QtCore import Qt, QProcess, QProcessEnvironment, QTimer
from PyQt6.QtGui import QFont, QColor, QTextCursor

ROOT = Path(__file__).parent

BUSY_NOTICE_SEC = 3  # 실행 후 이 시간(초)이 지나도 끝나지 않으면 '작업 중' 표시줄을 띄움
# 하위 스크립트 출력에서 진행 상황 추출: 들여쓴 "  [3/45] ..." = 항목 진행, 줄 맨 앞 "[2/3] ..." = 단계
_ITEM_PROGRESS_RE  = re.compile(r"^\s+\[(\d+)/(\d+)\]")
_STAGE_PROGRESS_RE = re.compile(r"^\[(\d+)/(\d+)\]\s*(.*)")


def format_elapsed(seconds: float) -> str:
    """초 단위 소요 시간을 'H시간 M분 S초' 형태의 한국어 문자열로 변환"""
    total = int(round(seconds))
    h, rem = divmod(total, 3600)
    m, s = divmod(rem, 60)
    if h:
        return f"{h}시간 {m}분 {s}초"
    if m:
        return f"{m}분 {s}초"
    return f"{s}초"

# 결산월 콤보박스 인덱스 → 결산월 매핑 (addItems 순서와 반드시 일치시킬 것)
_FY_MONTH_BY_INDEX = {0: 12, 1: 6, 2: 9}


# ──────────────────────────────────────────────────────────────────────────────
# 회사 목록 자동 감지
# ──────────────────────────────────────────────────────────────────────────────

def detect_js_companies() -> list[str]:
    """java_script_companies/ 하위 폴더 중 task_list_*.xlsx가 있는 폴더를 회사로 간주"""
    js_dir = ROOT / "java_script_companies"
    if not js_dir.exists():
        return []
    companies = []
    for p in sorted(js_dir.iterdir()):
        if p.is_dir() and not p.name.startswith((".", "_")):
            if any(p.glob("task_list_*.xlsx")):
                companies.append(p.name)
    return companies


def detect_journal_companies() -> list[str]:
    """journal_analyzer/ 하위 폴더를 회사로 간주"""
    ja_dir = ROOT / "journal_analyzer"
    if not ja_dir.exists():
        return []
    return sorted(
        p.name for p in ja_dir.iterdir()
        if p.is_dir() and not p.name.startswith((".", "_", "__"))
    )


def detect_interest_companies() -> list[str]:
    """interest_analyzer/ 하위 폴더를 회사로 간주"""
    ia_dir = ROOT / "account_analyzer" / "interest_analyzer"
    if not ia_dir.exists():
        return []
    return sorted(
        p.name for p in ia_dir.iterdir()
        if p.is_dir() and not p.name.startswith((".", "_", "__"))
    )


def detect_interest_company_scripts() -> dict:
    """interest_analyzer/<회사>/ 안에 회사 전용 스크립트(예: samdong의
    interest_expense_analysis_samdong.py)가 있으면 {회사명: 스크립트경로}로 반환.
    이런 회사는 journal_analyzer 분개장 데이터에서 직접 추출하므로
    interest_analyzer/<회사>/input 폴더가 필요 없다 — dae_il처럼 감사인이 정리한
    거래처원장을 input에 직접 넣어야 하는 공용 interest_expense_analysis.py <회사명>
    방식과는 다르다(2026-09-08)."""
    ia_dir = ROOT / "account_analyzer" / "interest_analyzer"
    scripts = {}
    if not ia_dir.exists():
        return scripts
    for p in ia_dir.iterdir():
        if not p.is_dir() or p.name.startswith((".", "_", "__")):
            continue
        found = list(p.glob("interest_expense_analysis_*.py"))
        if found:
            scripts[p.name] = found[0]
    return scripts


def detect_lease_companies() -> list[str]:
    """lease_analyzer/input_data/ 의 파일명에서 회사명 추출"""
    in_dir = ROOT / "account_analyzer" / "lease_analyzer" / 'input_data'
    if not in_dir.exists():
        return []
    _pat = re.compile(r'^lease_(.+)_information_', re.IGNORECASE)
    companies = set()
    for f in in_dir.iterdir():
        if f.is_file() and f.suffix.lower() == '.xlsx' and not f.name.startswith('~$'):
            m = _pat.match(f.name)
            if m:
                companies.add(m.group(1))
    return sorted(companies)


def detect_lease_input_files() -> list[tuple[str, str]]:
    """lease_analyzer/input_data/ 내 파일별 (표시명, 파일명) 목록 반환"""
    in_dir = ROOT / "account_analyzer" / "lease_analyzer" / 'input_data'
    if not in_dir.exists():
        return []
    _pat = re.compile(r'^lease_(.+)_information_(.+)\.xlsx$', re.IGNORECASE)
    files = []
    for f in sorted(in_dir.iterdir()):
        if f.is_file() and f.suffix.lower() == '.xlsx' and not f.name.startswith('~$'):
            m = _pat.match(f.name)
            if m:
                company, year = m.group(1), m.group(2)
                files.append((f'{company}  [{year}]', f.name))
    return files


def detect_dep_input_files() -> list[tuple[str, str]]:
    """depreciation_analyzer/input_data/ 내 파일별 (표시명, 파일명) 목록 반환"""
    in_dir = ROOT / "account_analyzer" / "depreciation_analyzer" / 'input_data'
    if not in_dir.exists():
        return []
    _pat = re.compile(r'^depreciation_(.+)_information_(.+)\.xlsx$', re.IGNORECASE)
    files = []
    for f in sorted(in_dir.iterdir()):
        if f.is_file() and f.suffix.lower() == '.xlsx' and not f.name.startswith('~$') and 'template' not in f.name.lower():
            m = _pat.match(f.name)
            if m:
                company, year = m.group(1), m.group(2)
                files.append((f'{company}  [{year}]', f.name))
    return files


def detect_sev_input_files() -> list[tuple[str, str]]:
    """severance_analyzer/input_data/ 내 파일별 (표시명, 파일명) 목록 반환"""
    in_dir = ROOT / "account_analyzer" / "severance_analyzer_for_Non_listing_company" / 'input_data'
    if not in_dir.exists():
        return []
    _pat = re.compile(r'^severance_(.+)_information_(.+)\.xlsx$', re.IGNORECASE)
    files = []
    for f in sorted(in_dir.iterdir()):
        if f.is_file() and f.suffix.lower() == '.xlsx' and not f.name.startswith('~$') and 'template' not in f.name.lower():
            m = _pat.match(f.name)
            if m:
                company, year = m.group(1), m.group(2)
                files.append((f'{company}  [{year}]', f.name))
    return files

def detect_leave_input_files() -> list[tuple[str, str]]:
    """accrued_leave_liability_analyzer/input_data/ 내 파일별 (표시명, 파일명) 목록 반환"""
    in_dir = ROOT / "account_analyzer" / "accrued_leave_liability_analyzer" / 'input_data'
    if not in_dir.exists():
        return []
    _pat = re.compile(r'^leave_(.+)_information_(.+)\.xlsx$', re.IGNORECASE)
    files = []
    for f in sorted(in_dir.iterdir()):
        if f.is_file() and f.suffix.lower() == '.xlsx' and not f.name.startswith('~$') and 'template' not in f.name.lower():
            m = _pat.match(f.name)
            if m:
                company, year = m.group(1), m.group(2)
                files.append((f'{company}  [{year}]', f.name))
    return files


def detect_ar_allowance_input_files() -> list[tuple[str, str]]:
    """ar_allowance_analyzer/input_data/ 내 파일별 (표시명, 파일명) 목록 반환"""
    in_dir = ROOT / "account_analyzer" / "ar_allowance_analyzer" / 'input_data'
    if not in_dir.exists():
        return []
    _pat = re.compile(r'^ar_allowance_(.+)_information_(.+)\.xlsx$', re.IGNORECASE)
    files = []
    for f in sorted(in_dir.iterdir()):
        if f.is_file() and f.suffix.lower() == '.xlsx' and not f.name.startswith('~$') and 'template' not in f.name.lower():
            m = _pat.match(f.name)
            if m:
                company, year = m.group(1), m.group(2)
                files.append((f'{company}  [{year}]', f.name))
    return files


def detect_cb_input_files() -> list[tuple[str, str]]:
    """convertible_analyzer/input_data/ 내 파일별 (표시명, 파일명) 목록 반환"""
    in_dir = ROOT / "account_analyzer" / "convertible_analyzer" / 'input_data'
    if not in_dir.exists():
        return []
    _pat = re.compile(r'^convertible_(.+)_information_(.+)\.xlsx$', re.IGNORECASE)
    files = []
    for f in sorted(in_dir.iterdir()):
        if f.is_file() and f.suffix.lower() == '.xlsx' and not f.name.startswith('~$') and 'template' not in f.name.lower():
            m = _pat.match(f.name)
            if m:
                files.append((f'{m.group(1)}  [{m.group(2)}]', f.name))
    return files


def detect_actuarial_input_files() -> list[tuple[str, str, str]]:
    """actuarial_analyzer/input_data/ 내 (표시명, 인자종류, 파일명) 목록 — 입력파일(xlsx) + 아직 입력파일이 없는 계리보고서 PDF"""
    in_dir = ROOT / "account_analyzer" / "actuarial_analyzer_for_listing_company" / 'input_data'
    if not in_dir.exists():
        return []
    _pat = re.compile(r'^actuarial_(.+)_information_(.+)\.xlsx$', re.IGNORECASE)
    files, used_pdfs = [], set()
    for f in sorted(in_dir.iterdir()):
        if f.is_file() and f.suffix.lower() == '.xlsx' and not f.name.startswith('~$'):
            m = _pat.match(f.name)
            if m:
                files.append((f'{m.group(1)}  [{m.group(2)}]', '--file', f.name))
                wb = None
                try:
                    import openpyxl
                    # read_only 모드는 파일 핸들을 계속 붙잡으므로 반드시 close() — 안 하면 엑셀 저장 시 공유 위반
                    wb = openpyxl.load_workbook(f, read_only=True)
                    for row in wb['기준정보'].iter_rows(min_row=2, values_only=True):
                        if row and row[0] == '계리보고서 PDF 파일명' and row[1]:
                            _pn = str(row[1]).strip()
                            used_pdfs.add(_pn if _pn.lower().endswith('.pdf') else _pn + '.pdf')
                except Exception:
                    pass
                finally:
                    if wb is not None:
                        wb.close()
    for f in sorted(in_dir.iterdir()):
        if f.is_file() and f.suffix.lower() == '.pdf' and f.name not in used_pdfs:
            files.append((f'[PDF·입력파일 자동생성] {f.name}', '--pdf', f.name))
    return files


AFC_DIR = ROOT / "workpaper_tools" / "audit_findings_checklist"
FSS_DIR = ROOT / "fss_search" / "fss-audit-starter" / "fss-audit"

# 감리 지적사항 체크리스트 단계 — (표시명, main.py 인자, 회사 선택 방식)
# 회사 선택 방식: None=불필요, "accounts"=input_accounts에 계정리스트가 있는 회사,
#                 "mapped"=그중 계정 매칭(6번)까지 끝난 회사
AFC_STEPS = [
    ("현황 보기 (status)", ["status"], None),
    ("1. 새 원문 추출·분할 + 예상 비용 확인 (API 비용 없음)", ["run-all"], None),
    ("2. 구조화 실행 — 배치 (반값, 수 분~1시간)", ["run-all", "--yes", "--batch"], None),
    ("2. 구조화 실행 — 즉시 (정상가)", ["run-all", "--yes"], None),
    ("3. 검토 엑셀 내보내기 (review-export)", ["review-export"], None),
    ("5. 검토 결과 DB 반영 (review-import)", ["review-import"], None),
    ("6. 회사 계정 매칭 (map)", ["map"], "accounts"),
    ("7. 체크리스트 생성 (report)", ["report"], "mapped"),
    ("진행 중인 배치 취소 (batch-cancel)", ["batch-cancel"], None),
]


def detect_afc_account_files() -> list[tuple[str, Path]]:
    """audit_findings_checklist/input_accounts/ 의 계정명리스트 → (회사명=파일명, 파일) 목록"""
    in_dir = AFC_DIR / "input_accounts"
    if not in_dir.exists():
        return []
    return [(f.stem, f) for f in sorted(in_dir.iterdir())
            if f.is_file() and f.suffix.lower() in (".xlsx", ".csv") and not f.name.startswith("~$")]


def detect_afc_mapped_companies() -> list[str]:
    """체크리스트 DB(account_mappings)에 계정 매칭이 끝난 회사명 목록 (읽기 전용 조회)"""
    db = AFC_DIR / "data" / "findings.db"
    if not db.exists():
        return []
    import sqlite3
    try:
        conn = sqlite3.connect(f"file:{db.as_posix()}?mode=ro", uri=True)
        try:
            rows = conn.execute("SELECT DISTINCT company FROM account_mappings ORDER BY company").fetchall()
        finally:
            conn.close()
    except sqlite3.Error:
        return []
    return [r[0] for r in rows]

# ──────────────────────────────────────────────────────────────────────────────
# 도구 정의
# ──────────────────────────────────────────────────────────────────────────────

TOOLS = [
    {
        "category": "감사자료 extractor",
        "name": "Playwright 자동화 (run.js)",
        "desc": "task_list 기반 웹 자동화 (계정별원장 다운로드, 분개장 AI 분석 등)",
        "cmd": ["node", "run.js"],
        "cwd": str(ROOT),
        "company": "js",        # detect_js_companies()
        "extra": None,
    },
    {
        "category": "분개장분석_파이썬",
        "name": "분개장분석_파이썬 (journal_analyzer)",
        "desc": "분개장 데이터를 분석번호 선택 실행 (벤포드·거래처비교·심층분석 등)\n비워두면 task_list에서 Y 표시된 전체 분석 실행",
        "cmd": ["python", str(ROOT / "journal_analyzer" / "main_analyzer.py")],
        "cwd": str(ROOT),
        "company": "journal",   # detect_journal_companies()
        "extra": "task_filter",
    },
    {
        "category": "Data_Injector",
        "name": "데이터 주입 - JS회사 (data_injector)",
        "desc": "mapping_list 기반으로 감사조서 엑셀에 데이터를 자동 주입 (java_script_companies 회사)",
        "cmd": ["python", str(ROOT / "workpaper_tools" / "report" / "data_injector.py"), "--base", "java_script_companies"],
        "cwd": str(ROOT / "workpaper_tools" / "report"),
        "company": "js",
        "extra": None,
    },
    {
        "category": "Data_Injector",
        "name": "데이터 주입 - journal회사 (data_injector)",
        "desc": "mapping_list 기반으로 감사조서 엑셀에 데이터를 자동 주입 (journal_analyzer 회사)",
        "cmd": ["python", str(ROOT / "workpaper_tools" / "report" / "data_injector.py"), "--base", "journal_analyzer"],
        "cwd": str(ROOT / "workpaper_tools" / "report"),
        "company": "journal",
        "extra": None,
    },
    {
        "category": "리스 분석",
        "name": "리스 스케줄 생성 (lease_schedule)",
        "desc": "⚠ 실행 전 account_analyzer/lease_analyzer/input_data/ 폴더에 lease_{회사명}_information_{연도}.xlsx 파일을 먼저 업로드하세요.\nK-IFRS 1116 리스 회계처리 — 계약별 요약 + 월별 상각 스케줄 생성",
        "cmd": ["python", str(ROOT / "account_analyzer" / "lease_analyzer" / "lease_schedule.py")],
        "cwd": str(ROOT / "account_analyzer" / "lease_analyzer"),
        "company": "lease_file",
        "extra": None,
    },
    {
        "category": "리스 분석",
        "name": "리스 완전성 검토 - JS회사 (lease_filter)",
        "desc": "K-IFRS 1116 리스 완전성 검토 — 회사 미선택 시 input_data 직접분석, 선택 시 java_script_companies 회사의 results 연계",
        "cmd": ["python", str(ROOT / "account_analyzer" / "lease_analyzer" / "lease_filter.py"), "--base", "java_script_companies"],
        "cwd": str(ROOT / "account_analyzer" / "lease_analyzer"),
        "company": "optional_js",
        "extra": "optional_company",
    },
    {
        "category": "리스 분석",
        "name": "리스 완전성 검토 - journal회사 (lease_filter)",
        "desc": "K-IFRS 1116 리스 완전성 검토 — journal_analyzer 회사의 results 폴더 연계",
        "cmd": ["python", str(ROOT / "account_analyzer" / "lease_analyzer" / "lease_filter.py"), "--base", "journal_analyzer"],
        "cwd": str(ROOT / "account_analyzer" / "lease_analyzer"),
        "company": "journal",
        "extra": None,
    },
    {
        "category": "감가상각 검증",
        "name": "감가상각비 검증 (depreciation_schedule)",
        "desc": "⚠ 실행 전 account_analyzer/depreciation_analyzer/input_data/ 폴더에 depreciation_{회사명}_information_fy{연도}.xlsx 파일을 먼저 업로드하세요 (build_template.py로 표준 템플릿 생성 가능).\n유형자산·투자부동산 감가상각비 재계산(정액법/정률법) — 계정과목별 소계가 있는 고정자산명세서 생성, 회사계상액과 자동 대사",
        "cmd": ["python", str(ROOT / "account_analyzer" / "depreciation_analyzer" / "depreciation_schedule.py")],
        "cwd": str(ROOT / "account_analyzer" / "depreciation_analyzer"),
        "company": "dep_file",
        "extra": None,
    },
    {
        "category": "퇴직급여충당부채 검증",
        "name": "퇴직급여충당부채 검증 (severance_schedule)",
        "desc": "⚠ 실행 전 account_analyzer/severance_analyzer_for_Non_listing_company/input_data/ 폴더에 severance_{회사명}_information_fy{연도}.xlsx 파일을 먼저 업로드하세요 (build_template.py로 표준 템플릿 생성 가능, 파일 안에 '당기정보'/'전기정보' 두 시트 포함).\n일반기업회계기준 퇴직금 추계액 방식 — 인원별 재직일수·급여로 당기말 잔액 재계산, 회사계상액과 자동 대사, 신규입사자/퇴사자 명단 자동 산출",
        "cmd": ["python", str(ROOT / "account_analyzer" / "severance_analyzer_for_Non_listing_company" / "severance_schedule.py")],
        "cwd": str(ROOT / "account_analyzer" / "severance_analyzer_for_Non_listing_company"),
        "company": "sev_file",
        "extra": None,
    },
    {
        "category": "퇴직급여충당부채 검증",
        "name": "확정급여채무 계리보고서 검증 — 상장사 K-IFRS (actuarial_review)",
        "desc": "⚠ 실행 전 account_analyzer/actuarial_analyzer_for_listing_company/input_data/ 폴더에 계리평가보고서 PDF를 넣으세요. PDF를 고르면 actuarial_{회사명}_information_fy{연도}.xlsx 입력파일이 자동 생성되고, 이후에는 그 입력파일을 고르면 됩니다('기준정보'에 회사계상·운용사·분개장 금액 입력 시 대사 추가).\nK-IFRS 1019 예측단위적립방식 DBO — DBO를 재계산하지 않고 보고서 롤포워드·표 간 연결(재무상태표↔변동표↔손익·OCI)·민감도·만기·인원현황 정합성 검증, 이자비용·이자수익 재계산, 할인율 민감도 2차 보간으로 재무적가정 보험수리적손익 재추정, 할인율 vs 수익률곡선, 경험조정 규모, 회사계상 대사",
        "cmd": ["python", str(ROOT / "account_analyzer" / "actuarial_analyzer_for_listing_company" / "actuarial_review.py")],
        "cwd": str(ROOT / "account_analyzer" / "actuarial_analyzer_for_listing_company"),
        "company": "actuarial_file",
        "extra": None,
    },
    {
        "category": "연월차충당부채 검증",
        "name": "연월차충당부채 검증 (leave_schedule)",
        "desc": "⚠ 실행 전 account_analyzer/accrued_leave_liability_analyzer/input_data/ 폴더에 leave_{회사명}_information_fy{연도}.xlsx 파일을 먼저 업로드하세요 (build_template.py로 표준 템플릿 생성 가능, 파일 안에 '당기정보'/'전기정보' 두 시트 포함).\n잔여연차일수×1일통상임금 방식 — 기초 이월잔여일수(입력)에 근로기준법 산식으로 계산한 당기 부여일수를 얹어 당기말 잔액 재계산, 회사계상액과 자동 대사, 신규입사자/퇴사자 명단 자동 산출. '기준정보' 시트에서 입사기준/회계기준 선택 가능",
        "cmd": ["python", str(ROOT / "account_analyzer" / "accrued_leave_liability_analyzer" / "leave_schedule.py")],
        "cwd": str(ROOT / "account_analyzer" / "accrued_leave_liability_analyzer"),
        "company": "leave_file",
        "extra": None,
    },
    {
        "category": "매출채권 대손충당금 검증",
        "name": "매출채권 대손충당금 검증 (ar_allowance_schedule)",
        "desc": "⚠ 실행 전 account_analyzer/ar_allowance_analyzer/input_data/ 폴더에 ar_allowance_{회사명}_information_fy{연도}.xlsx 파일을 먼저 업로드하세요 (build_template.py로 표준 템플릿 생성 가능).\n발생일 기준 경과개월수(3/6/9/12개월/12개월초과)로 연령분석 — 비상장사는 회사설정 대손율, 상장사는 앱이 계산한 전이율(roll rate) 기반 누적손실률 적용. 개별평가(부도/회생/소송)·특수관계자채권 분리, 회사계상액과 자동 대사",
        "cmd": ["python", str(ROOT / "account_analyzer" / "ar_allowance_analyzer" / "ar_allowance_schedule.py")],
        "cwd": str(ROOT / "account_analyzer" / "ar_allowance_analyzer"),
        "company": "ar_file",
        "extra": None,
    },
    {
        "category": "전환사채 평가 검증",
        "name": "전환사채 전환권평가·회계처리 검증 (convertible_schedule)",
        "desc": "⚠ 실행 전 account_analyzer/convertible_analyzer/input_data/ 폴더에 convertible_{회사명}_information_fy{연도}.xlsx 파일을 먼저 업로드하세요 (build_template.py로 표준 템플릿 생성 가능).\nK-IFRS 1032 부채·자본(전환권대가) 분리와 발행일 분개, 유효이자율 상각표, 분기별 전환권조정 상각표(1분기·반기·3분기·결산, 연도 소계·검증), 전환·조기상환 처리, 회사계상 대사.\n매도청구권 평가방법 선택(입력파일 기준/별도격자/W/WO 총액교환형). 조기상환권 분리 선택(입력파일 기준/분리/비분리): 분리 시 Put을 파생상품부채로 인식하고 주계약만 상각, 파생상품(Put·매도청구권) 평가시점별 공정가치·평가손익 표. 내재 Put 밀접관련 검토 시트(K-IFRS 1109 B4.3.5(5), 행사일별 행사가격 vs 상각후원가).\nTF 이항격자(주별 52 / 일별 252단계 선택)로 공정가치(전환권·조기상환청구권·매도청구권) 독립 재계산 후 외부평가보고서와 대사, 민감도. 유동성 분류·리픽싱·최대주주 콜 검토사항 자동 표시",
        "cmd": ["python", str(ROOT / "account_analyzer" / "convertible_analyzer" / "convertible_schedule.py")],
        "cwd": str(ROOT / "account_analyzer" / "convertible_analyzer"),
        "company": "cb_file",
        "extra": None,
    },
    {
        "category": "녹음 텍스트 변환",
        "name": "감사 녹음 텍스트 변환 (audio_transcriber)",
        "desc": "⚠ 실행 전 audio_transcriber/input/ 폴더에 녹음 파일(mp3/m4a/wav 등)을 넣으세요.\nfaster-whisper(large-v3-turbo)로 한국어 텍스트 변환 → output/ 폴더에 타임스탬프 대화록(.txt)과 자막(.srt) 생성. 이미 변환된 파일은 건너뜀. 최초 실행 시 모델(약 1.6GB) 다운로드.",
        "cmd": ["python", str(ROOT / "audio_transcriber" / "transcribe.py")],
        "cwd": str(ROOT / "audio_transcriber"),
        "company": None,
        "extra": None,
    },
    {
        "category": "PDF 민감정보 삭제",
        "name": "PDF 민감정보 삭제·대체 (pdf_redactor)",
        "desc": "⚠ 실행 전 workpaper_tools/pdf_redactor/input/ 폴더에 PDF를 넣고, rules/redact_rules.xlsx [대체목록]에 회사명·거래처명 → 대체어를 입력하세요 (최초 실행 시 템플릿 자동 생성).\n원문 텍스트를 PDF에서 실제 삭제 후 대체어 기입 + 계좌번호·사업자번호·전화번호 등 자동 탐지 + 이미지(로고 등) 전부 삭제 → output/ 에 _비식별.pdf / .docx 생성 후 결과 파일 재검증. 처리내역은 logs/ (원문 포함, 외부 전달 금지).",
        "cmd": ["python", str(ROOT / "workpaper_tools" / "pdf_redactor" / "redact_pdf.py")],
        "cwd": str(ROOT / "workpaper_tools" / "pdf_redactor"),
        "company": None,
        "extra": "pdf_opts",  # 실행방식·출력형식·이미지·규칙파일·파일명 선택
    },
    {
        "category": "시트 분리",
        "name": "엑셀 시트 분리 (sheet_splitter)",
        "desc": "시트명 기준(sheet) 또는 컬럼값 기준(col)으로 엑셀 파일을 분리",
        "cmd": ["python", str(ROOT / "workpaper_tools" / "sheet_splitter" / "split_sheets.py")],
        "cwd": str(ROOT / "workpaper_tools" / "sheet_splitter"),
        "company": None,
        "extra": "sheet_mode",  # 모드 선택
    },
    {
        "category": "파일 분류",
        "name": "감사조서 파일 분류 - JS회사 (file_classifier)",
        "desc": "오딧로비 업로드를 위한 파일 분류 — 키워드 기반 감사 조서 자동 분류 GUI (java_script_companies 회사)\n▶ [실행] 클릭 → 분류기 창에서 [원본 폴더 선택](회사에서 받은 파일이 든 폴더, 위치 무관)과 [대상 폴더 선택](감사조서 저장 위치, 회사 선택 시 회사 폴더로 자동 지정·변경 가능)을 한 뒤 분류 시작.\n⚠ 파일은 복사가 아니라 이동됨 / 하위 폴더 파일까지 모두 분류(예: 제출자료_1차 폴더만 선택하면 그 아래 A\A-1 등 전부 처리)",
        "cmd": ["python", str(ROOT / "workpaper_tools" / "file_classifier" / "main.py"), "--base", "java_script_companies"],
        "cwd": str(ROOT / "workpaper_tools" / "file_classifier"),
        "company": "js",
        "extra": "company_flag",
    },
    {
        "category": "파일 분류",
        "name": "감사조서 파일 분류 - journal회사 (file_classifier)",
        "desc": "오딧로비 업로드를 위한 파일 분류 — 키워드 기반 감사 조서 자동 분류 GUI (journal_analyzer 회사)\n▶ [실행] 클릭 → 분류기 창에서 [원본 폴더 선택](회사에서 받은 파일이 든 폴더, 위치 무관)과 [대상 폴더 선택](감사조서 저장 위치, 회사 선택 시 회사 폴더로 자동 지정·변경 가능)을 한 뒤 분류 시작.\n⚠ 파일은 복사가 아니라 이동됨 / 하위 폴더 파일까지 모두 분류(예: 제출자료_1차 폴더만 선택하면 그 아래 A\A-1 등 전부 처리)",
        "cmd": ["python", str(ROOT / "workpaper_tools" / "file_classifier" / "main.py"), "--base", "journal_analyzer"],
        "cwd": str(ROOT / "workpaper_tools" / "file_classifier"),
        "company": "journal",
        "extra": "company_flag",
    },
    {
        "category": "적정성 분석",
        "name": "이자비용 적정성 분석 (interest_expense_analysis)",
        "desc": "차입금 잔액 기반 일별 이자 계산 → 실제 이자비용과 비교 검증. dae_il처럼 감사인이 손으로 정리한 거래처원장은 account_analyzer/interest_analyzer/<회사>/input에 직접 넣어야 함.\n⚠ samdong처럼 journal_analyzer에 이미 분개장 데이터가 있는 회사는 input 폴더가 필요 없음 — 회사 폴더 안에 전용 스크립트(interest_expense_analysis_<회사>.py)가 있으면 그 스크립트가 journal_analyzer 원장에서 직접 추출해 자동 실행됨.",
        "cmd": ["python", str(ROOT / "account_analyzer" / "interest_analyzer" / "interest_expense_analysis.py")],
        "cwd": str(ROOT / "account_analyzer" / "interest_analyzer"),
        "company": "interest",
        "extra": None,
    },
    {
        "category": "증빙 대사",
        "name": "감사 샘플 증빙 대사 (sample_evidence_reviewer)",
        "desc": "샘플 목록과 증빙(이미지·PDF·엑셀)을 나란히 띄워 적정/부적정/보류를 판정하는 브라우저 화면.\n"
                "▶ 회사를 고르고 실행 → 그 회사 journal_analyzer/<회사>/results/ 의 15번 감사샘플링 결과(15_감사샘플링_날짜.xlsx 또는 분석결과_<회사>.xlsx)가 샘플 목록에 표시됨(빈 증빙확인 칸을 채움). input/ 폴더 엑셀도 함께 표시.\n"
                "증빙 폴더: 파일명에 증빙번호·샘플번호·전표번호가 들어 있으면 자동 연결(하위 폴더 포함).\n"
                "판정할 때마다 output/<원본명>_검토결과.xlsx 에 자동 저장되고, 다시 열면 이어서 검토. 원본은 수정하지 않음.\n"
                "⚠ 사용을 마치면 [중지]를 눌러 서버를 종료하세요.",
        "cmd": ["python", "-m", "streamlit", "run",
                str(ROOT / "workpaper_tools" / "sample_evidence_reviewer" / "app.py"),
                "--browser.gatherUsageStats", "false", "--"],   # '--' 뒤 --company 는 app.py 인자
        "cwd": str(ROOT / "workpaper_tools" / "sample_evidence_reviewer"),
        "company": "journal",
        "extra": "company_flag",
    },
    {
        "category": "분개장분석_파이썬",
        "name": "JET 분개 테스트 (jet_app)",
        "desc": "회사 위험 질문 12개와 전체 중요성으로 고위험 분개를 추출하는 브라우저 화면(시나리오 63개, 팩 A~H).\n"
                "▶ 회사를 고르고 실행 → ① 데이터 검증·계정그룹 확인 ② 중요성·위험 질문 ③ 실행 ④ 결과 엑셀(5시트).\n"
                "분개장은 기존 journal_analyzer 엔진으로 불러오며 결과는 jet_app/output/<회사>/ 에 저장. 답변·설정은 회사 프로필에 저장되어 다음에 재사용.\n"
                "⚠ 사용을 마치면 [중지]를 눌러 서버를 종료하세요.",
        "cmd": ["python", "-m", "streamlit", "run", str(ROOT / "jet_app" / "app.py"),
                "--browser.gatherUsageStats", "false", "--"],   # '--' 뒤 --company 는 app.py 인자
        "cwd": str(ROOT / "jet_app"),
        "company": "journal",
        "extra": "company_flag",
    },
    {
        "category": "주석 검증",
        "name": "감사주석 검증 - JS회사 (note_verifier)",
        "desc": "정산표/DSD와 감사조서 주석을 시트별 비교 검증 — 블록1 자동채움 + 차이 색상 표시 (java_script_companies 회사)",
        "cmd": ["python", str(ROOT / "workpaper_tools" / "note_verifier" / "note_verifier.py"), "--base", "java_script_companies"],
        "cwd": str(ROOT),
        "company": "js",
        "extra": "company_flag",
    },
    {
        "category": "주석 검증",
        "name": "감사주석 검증 - journal회사 (note_verifier)",
        "desc": "정산표/DSD와 감사조서 주석을 시트별 비교 검증 — 블록1 자동채움 + 차이 색상 표시 (journal_analyzer 회사)",
        "cmd": ["python", str(ROOT / "workpaper_tools" / "note_verifier" / "note_verifier.py"), "--base", "journal_analyzer"],
        "cwd": str(ROOT),
        "company": "journal",
        "extra": "company_flag",
    },
    {
        "category": "감리 체크리스트",
        "name": "감리 지적사항 체크리스트 (audit_findings_checklist)",
        "desc": "감리 지적사례(PDF/HWP)를 구조화한 DB와 회사 계정리스트를 대사해 위험·확인사항 체크리스트 엑셀 생성.\n"
                "순서: 1 → 2 → 3 → (4. output의 review 엑셀을 직접 검토·저장) → 5 → 6 → 7\n"
                "1~5는 회사와 무관한 공통 지적사항 DB 작업, 6·7은 회사별 작업. "
                "6·7은 input_accounts 폴더에 계정명리스트(파일명=회사명.xlsx/csv)를 넣은 회사만 선택됨.\n"
                "⚠ 2번(구조화)·6번(매칭)은 Claude API 비용 발생 — .env의 ANTHROPIC_API_KEY 필요. "
                "data/input_pdfs/output 폴더는 Git에 없으므로 PC 간 직접 복사해야 함.",
        "cmd": ["python", str(AFC_DIR / "main.py")],
        "cwd": str(AFC_DIR),
        "company": "afc",
        "extra": "afc_step",
    },
    {
        "category": "금감원 자료 검색",
        "name": "금감원 회계 참고자료 검색 (fss_search)",
        "desc": "금감원 회계업무자료 Open API(주석공시 모범사례·K-IFRS/일반기준 질의회신·내부회계·심사감리지적사례·외부감사 업무자료/FAQ)를 수집해 로컬 DB에 쌓고 키워드로 검색하는 화면.\n"
                "▶ [실행] 클릭 → 브라우저에 검색 화면(http://localhost:8510)이 열림. 왼쪽 사이드바에서 연도·자료를 골라 [수집 및 저장], 가운데에서 검색어 입력(관련 기준서 번호도 검색됨). 첨부파일은 금감원 주소만 내려받음.\n"
                "⚠ fss_search/fss-audit-starter/fss-audit/.env 에 FSS_API_KEY(32자리 인증키)를 먼저 넣어야 수집됨 (.env.example 참고). 사용을 마치면 [중지]를 눌러 서버를 종료하세요.",
        "cmd": ["python", str(FSS_DIR / "run_app.py")],
        "cwd": str(FSS_DIR),
        "company": None,
        "extra": None,
    },
]


# ──────────────────────────────────────────────────────────────────────────────
# 메인 윈도우
# ──────────────────────────────────────────────────────────────────────────────

class Launcher(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("감사 자동화 런처")
        self.resize(900, 640)
        self._process: QProcess | None = None
        self._start_time: float | None = None

        self._js_companies = detect_js_companies()
        self._journal_companies = detect_journal_companies()
        self._interest_companies = detect_interest_companies()
        self._interest_company_scripts = detect_interest_company_scripts()
        self._lease_companies = detect_lease_companies()
        self._lease_input_files: list[tuple[str, str]] = detect_lease_input_files()
        self._dep_input_files: list[tuple[str, str]] = detect_dep_input_files()
        self._sev_input_files: list[tuple[str, str]] = detect_sev_input_files()
        self._leave_input_files: list[tuple[str, str]] = detect_leave_input_files()
        self._ar_input_files: list[tuple[str, str]] = detect_ar_allowance_input_files()
        self._cb_input_files: list[tuple[str, str]] = detect_cb_input_files()
        self._actuarial_input_files: list[tuple[str, str, str]] = detect_actuarial_input_files()
        self._afc_account_files: list[tuple[str, Path]] = []
        self._stage_text = ""

        # 진행 표시줄 갱신용 1초 타이머 (실행 중에만 동작)
        self._busy_timer = QTimer(self)
        self._busy_timer.setInterval(1000)
        self._busy_timer.timeout.connect(self._on_busy_tick)

        self._build_ui()
        self._tool_list.setCurrentRow(0)

    # ── UI 구성 ──────────────────────────────────────────────────────────────

    def _build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        root_layout = QVBoxLayout(central)
        root_layout.setContentsMargins(12, 12, 12, 12)
        root_layout.setSpacing(8)

        # 제목
        title = QLabel("감사 자동화 런처")
        title.setFont(QFont("맑은 고딕", 14, QFont.Weight.Bold))
        root_layout.addWidget(title)

        sep = QFrame()
        sep.setFrameShape(QFrame.Shape.HLine)
        sep.setFrameShadow(QFrame.Shadow.Sunken)
        root_layout.addWidget(sep)

        # 상단: 도구 목록 + 설정 패널
        splitter = QSplitter(Qt.Orientation.Horizontal)
        root_layout.addWidget(splitter, stretch=1)

        # 왼쪽: 도구 목록
        left = QGroupBox("도구 목록")
        left_layout = QVBoxLayout(left)
        self._tool_list = QListWidget()
        self._tool_list.setFont(QFont("맑은 고딕", 10))
        for t in TOOLS:
            item = QListWidgetItem(f"[{t['category']}]  {t['name'].split('(')[0].strip()}")
            self._tool_list.addItem(item)
        self._tool_list.currentRowChanged.connect(self._on_tool_selected)
        left_layout.addWidget(self._tool_list)
        splitter.addWidget(left)

        # 오른쪽: 설정 패널
        right = QGroupBox("실행 설정")
        right_layout = QVBoxLayout(right)
        right_layout.setSpacing(10)

        self._lbl_name = QLabel("")
        self._lbl_name.setFont(QFont("맑은 고딕", 11, QFont.Weight.Bold))
        self._lbl_name.setWordWrap(True)
        right_layout.addWidget(self._lbl_name)

        self._lbl_desc = QLabel("")
        self._lbl_desc.setFont(QFont("맑은 고딕", 9))
        self._lbl_desc.setWordWrap(True)
        self._lbl_desc.setStyleSheet("color: #555;")
        right_layout.addWidget(self._lbl_desc)

        sep2 = QFrame()
        sep2.setFrameShape(QFrame.Shape.HLine)
        sep2.setFrameShadow(QFrame.Shadow.Sunken)
        right_layout.addWidget(sep2)

        # 회사 선택
        self._company_row = QWidget()
        co_layout = QHBoxLayout(self._company_row)
        co_layout.setContentsMargins(0, 0, 0, 0)
        co_layout.addWidget(QLabel("회사 선택:"))
        self._company_combo = QComboBox()
        self._company_combo.setFont(QFont("맑은 고딕", 10))
        self._company_combo.setMinimumWidth(160)
        co_layout.addWidget(self._company_combo)
        co_layout.addStretch()
        right_layout.addWidget(self._company_row)

        # 시트 필터 (JS 자동화 전용: --sheet 옵션)
        self._sheet_row = QWidget()
        sheet_layout = QHBoxLayout(self._sheet_row)
        sheet_layout.setContentsMargins(0, 0, 0, 0)
        sheet_layout.addWidget(QLabel("task_list 시트명(부분일치):"))
        self._sheet_input = QLineEdit()
        self._sheet_input.setFont(QFont("맑은 고딕", 10))
        self._sheet_input.setPlaceholderText("예: 벤포드법칙  또는  벤포드법칙, 전기  (쉼표로 다중 지정 / 비워두면 전체 실행)")
        self._sheet_input.setMinimumWidth(220)
        sheet_layout.addWidget(self._sheet_input)
        sheet_layout.addStretch()
        right_layout.addWidget(self._sheet_row)

        # 분析번호 필터 (journal_analyzer 전용: --task 옵션)
        self._task_row = QWidget()
        task_layout = QHBoxLayout(self._task_row)
        task_layout.setContentsMargins(0, 0, 0, 0)
        task_layout.addWidget(QLabel("분析번호 선택:"))
        self._task_input = QLineEdit()
        self._task_input.setFont(QFont("맑은 고딕", 10))
        self._task_input.setPlaceholderText("예: 14  또는  3 8 14 22  (공백 구분 / 비워두면 Y 전체 실행)")
        self._task_input.setMinimumWidth(220)
        task_layout.addWidget(self._task_input)
        task_layout.addStretch()
        right_layout.addWidget(self._task_row)

        # 시트 분리 모드
        self._mode_row = QWidget()
        mode_layout = QHBoxLayout(self._mode_row)
        mode_layout.setContentsMargins(0, 0, 0, 0)
        mode_layout.addWidget(QLabel("분리 모드:"))
        self._mode_combo = QComboBox()
        self._mode_combo.setFont(QFont("맑은 고딕", 10))
        self._mode_combo.addItems(["sheet  (시트명 기준)", "col  (컬럼값 기준)"])
        mode_layout.addWidget(self._mode_combo)
        mode_layout.addStretch()
        right_layout.addWidget(self._mode_row)

        # PDF 민감정보 삭제 옵션 (pdf_redactor 전용)
        self._pdf_row = QWidget()
        pdf_layout = QVBoxLayout(self._pdf_row)
        pdf_layout.setContentsMargins(0, 0, 0, 0)
        pdf_line1 = QHBoxLayout()
        pdf_line1.addWidget(QLabel("실행:"))
        self._pdf_mode_combo = QComboBox()
        self._pdf_mode_combo.setFont(QFont("맑은 고딕", 10))
        self._pdf_mode_combo.addItems(["변환 실행", "후보 조사만 (--scan, 파일 생성 안 함)"])
        pdf_line1.addWidget(self._pdf_mode_combo)
        pdf_line1.addWidget(QLabel("  출력:"))
        self._pdf_format_combo = QComboBox()
        self._pdf_format_combo.setFont(QFont("맑은 고딕", 10))
        self._pdf_format_combo.addItems(["PDF + Word", "PDF만", "Word만"])
        pdf_line1.addWidget(self._pdf_format_combo)
        self._pdf_keep_img = QCheckBox("이미지 유지 (기본: 이미지 전부 삭제)")
        pdf_line1.addWidget(self._pdf_keep_img)
        pdf_line1.addStretch()
        pdf_line2 = QHBoxLayout()
        pdf_line2.addWidget(QLabel("규칙 파일:"))
        self._pdf_rules_combo = QComboBox()
        self._pdf_rules_combo.setFont(QFont("맑은 고딕", 10))
        self._pdf_rules_combo.setMinimumWidth(220)
        pdf_line2.addWidget(self._pdf_rules_combo)
        pdf_line2.addWidget(QLabel("  파일명 포함:"))
        self._pdf_file_input = QLineEdit()
        self._pdf_file_input.setPlaceholderText("비우면 input/ 전체")
        pdf_line2.addWidget(self._pdf_file_input)
        pdf_line2.addStretch()
        pdf_layout.addLayout(pdf_line1)
        pdf_layout.addLayout(pdf_line2)
        right_layout.addWidget(self._pdf_row)

        # 단계 선택 (감리 지적사항 체크리스트 전용)
        self._afc_row = QWidget()
        afc_layout = QHBoxLayout(self._afc_row)
        afc_layout.setContentsMargins(0, 0, 0, 0)
        afc_layout.addWidget(QLabel("실행 단계:"))
        self._afc_combo = QComboBox()
        self._afc_combo.setFont(QFont("맑은 고딕", 10))
        self._afc_combo.addItems([label for label, _, _ in AFC_STEPS])
        self._afc_combo.currentIndexChanged.connect(self._on_afc_step_changed)
        afc_layout.addWidget(self._afc_combo)
        afc_layout.addStretch()
        right_layout.addWidget(self._afc_row)

        # 결산월 선택 (리스 스케줄 전용)
        self._fy_row = QWidget()
        fy_layout = QHBoxLayout(self._fy_row)
        fy_layout.setContentsMargins(0, 0, 0, 0)
        fy_layout.addWidget(QLabel("결산월:"))
        self._fy_combo = QComboBox()
        self._fy_combo.setFont(QFont("맑은 고딕", 10))
        self._fy_combo.addItems(["12월 결산 (1월~12월)", "6월 결산 (반기, 1월~6월)", "9월 결산 (1월~9월)"])
        fy_layout.addWidget(self._fy_combo)
        fy_layout.addStretch()
        right_layout.addWidget(self._fy_row)

        # 반기 등 중간결산 검토 (리스 스케줄·감가상각 검증 공용) — 12월 결산 법인의 상반기(1~6월) 검토처럼
        # 회계연도는 그대로 두고 계산기간만 특정월까지로 앞당길 때 사용 (결산월 자체를 바꾸는 위 콤보와는 별개)
        self._interim_row = QWidget()
        interim_layout = QHBoxLayout(self._interim_row)
        interim_layout.setContentsMargins(0, 0, 0, 0)
        self._interim_check = QCheckBox("반기(1~6월)만 계산 — 12월 결산 법인의 상반기 검토용 (기초잔액은 전기말 그대로, 당기는 1~6월만)")
        self._interim_check.setFont(QFont("맑은 고딕", 9))
        interim_layout.addWidget(self._interim_check)
        interim_layout.addStretch()
        right_layout.addWidget(self._interim_row)

        # 전환사채 검증 전용 옵션 — 격자 단계 수·조기상환권 분리 (2026-11-11 blue sky 요청)
        self._cb_row = QWidget()
        cb_layout = QHBoxLayout(self._cb_row)
        cb_layout.setContentsMargins(0, 0, 0, 0)
        cb_layout.addWidget(QLabel("격자:"))
        self._cb_steps_combo = QComboBox()
        self._cb_steps_combo.setFont(QFont("맑은 고딕", 10))
        self._cb_steps_combo.addItems(["주별 52단계/년 (빠름)", "일별 252단계/년 (정밀, 느림)"])
        cb_layout.addWidget(self._cb_steps_combo)
        cb_layout.addSpacing(16)
        cb_layout.addWidget(QLabel("조기상환권:"))
        self._cb_put_combo = QComboBox()
        self._cb_put_combo.setFont(QFont("맑은 고딕", 10))
        self._cb_put_combo.addItems(["입력파일 기준", "분리 (파생상품부채)", "비분리 (부채요소 포함)"])
        cb_layout.addWidget(self._cb_put_combo)
        cb_layout.addSpacing(16)
        cb_layout.addWidget(QLabel("매도청구권:"))
        self._cb_call_combo = QComboBox()
        self._cb_call_combo.setFont(QFont("맑은 고딕", 10))
        self._cb_call_combo.addItems(["입력파일 기준", "별도격자 (Compound)", "W/WO 총액교환형"])
        self._cb_call_combo.setToolTip("W/WO 총액교환형: MIN[Call, MAX(Put, Con, HV)], 콜 행사기간 전환 불가, "
                                       "Call 노드 무위험 할인(평가인 리뷰 #2 수정 요청 방식)")
        cb_layout.addWidget(self._cb_call_combo)
        cb_layout.addStretch()
        right_layout.addWidget(self._cb_row)

        right_layout.addStretch()

        # 실행 / 중지 버튼
        btn_row = QHBoxLayout()
        self._btn_run = QPushButton("▶  실행")
        self._btn_run.setFont(QFont("맑은 고딕", 11, QFont.Weight.Bold))
        self._btn_run.setMinimumHeight(38)
        self._btn_run.setStyleSheet(
            "QPushButton { background:#2563EB; color:white; border-radius:6px; }"
            "QPushButton:hover { background:#1D4ED8; }"
            "QPushButton:disabled { background:#9CA3AF; }"
        )
        self._btn_run.clicked.connect(self._run)

        self._btn_stop = QPushButton("■  중지")
        self._btn_stop.setFont(QFont("맑은 고딕", 11))
        self._btn_stop.setMinimumHeight(38)
        self._btn_stop.setEnabled(False)
        self._btn_stop.setStyleSheet(
            "QPushButton { background:#DC2626; color:white; border-radius:6px; }"
            "QPushButton:hover { background:#B91C1C; }"
            "QPushButton:disabled { background:#9CA3AF; }"
        )
        self._btn_stop.clicked.connect(self._stop)

        btn_row.addWidget(self._btn_run)
        btn_row.addWidget(self._btn_stop)
        right_layout.addLayout(btn_row)

        # 작업 중 표시 (실행 후 BUSY_NOTICE_SEC 초 경과 시 노출)
        self._busy_row = QWidget()
        busy_layout = QVBoxLayout(self._busy_row)
        busy_layout.setContentsMargins(0, 0, 0, 0)
        busy_layout.setSpacing(4)
        self._busy_label = QLabel("")
        self._busy_label.setFont(QFont("맑은 고딕", 9))
        self._busy_label.setStyleSheet("color:#2563EB;")
        self._busy_label.setWordWrap(True)
        self._busy_bar = QProgressBar()
        self._busy_bar.setMaximumHeight(16)
        self._busy_bar.setTextVisible(True)
        busy_layout.addWidget(self._busy_label)
        busy_layout.addWidget(self._busy_bar)
        self._busy_row.setVisible(False)
        right_layout.addWidget(self._busy_row)

        splitter.addWidget(right)
        splitter.setSizes([320, 560])

        # 하단: 로그 패널
        log_group = QGroupBox("실행 로그")
        log_layout = QVBoxLayout(log_group)
        self._log = QTextEdit()
        self._log.setReadOnly(True)
        self._log.setTextInteractionFlags(
            Qt.TextInteractionFlag.TextSelectableByMouse |
            Qt.TextInteractionFlag.TextSelectableByKeyboard
        )
        self._log.setFont(QFont("Consolas", 9))
        self._log.setStyleSheet("background:#1E1E1E; color:#D4D4D4;")
        log_layout.addWidget(self._log)

        log_btn_row = QHBoxLayout()
        log_btn_row.addStretch()
        btn_copy_log = QPushButton("로그 복사")
        btn_copy_log.setMaximumWidth(100)
        def _copy_log():
            try:
                cb = QApplication.clipboard()
                cb.setText(self._log.toPlainText())
            except Exception:
                pass
        btn_copy_log.clicked.connect(_copy_log)
        btn_save_log = QPushButton("로그 저장")
        btn_save_log.setMaximumWidth(100)
        def _save_log():
            import datetime, os
            log_dir = ROOT / "docs" / "logs"
            log_dir.mkdir(parents=True, exist_ok=True)
            fname = log_dir / f"launcher_log_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
            fname.write_text(self._log.toPlainText(), encoding="utf-8")
            self._log.append(f"[로그 저장 완료] {fname}")
        btn_save_log.clicked.connect(_save_log)
        btn_clear = QPushButton("로그 지우기")
        btn_clear.setMaximumWidth(100)
        btn_clear.clicked.connect(self._log.clear)
        log_btn_row.addWidget(btn_copy_log)
        log_btn_row.addWidget(btn_save_log)
        log_btn_row.addWidget(btn_clear)
        log_layout.addLayout(log_btn_row)
        root_layout.addWidget(log_group, stretch=1)

    # ── 도구 선택 시 패널 업데이트 ──────────────────────────────────────────

    def _on_tool_selected(self, idx: int):
        if idx < 0 or idx >= len(TOOLS):
            return
        t = TOOLS[idx]
        self._lbl_name.setText(t["name"])
        self._lbl_desc.setText(t["desc"])

        # 회사 선택 콤보
        self._company_combo.blockSignals(True)
        self._company_combo.clear()
        if t["company"] == "js":
            self._company_row.setVisible(True)
            self._company_combo.addItems(self._js_companies)
        elif t["company"] == "journal":
            self._company_row.setVisible(True)
            self._company_combo.addItems(self._journal_companies)
        elif t["company"] == "optional_js":
            self._company_row.setVisible(True)
            self._company_combo.addItem("(없음 — input_data 직접분석)")
            self._company_combo.addItems(self._js_companies)
        elif t["company"] == "interest":
            self._company_row.setVisible(True)
            self._company_combo.addItems(self._interest_companies)
        elif t["company"] == "lease":
            self._company_row.setVisible(True)
            self._company_combo.addItems(self._lease_companies)
        elif t["company"] == "lease_file":
            self._company_row.setVisible(True)
            self._lease_input_files = detect_lease_input_files()
            self._company_combo.addItems([d for d, _ in self._lease_input_files])
        elif t["company"] == "dep_file":
            self._company_row.setVisible(True)
            self._dep_input_files = detect_dep_input_files()
            self._company_combo.addItems([d for d, _ in self._dep_input_files])
        elif t["company"] == "sev_file":
            self._company_row.setVisible(True)
            self._sev_input_files = detect_sev_input_files()
            self._company_combo.addItems([d for d, _ in self._sev_input_files])
        elif t["company"] == "leave_file":
            self._company_row.setVisible(True)
            self._leave_input_files = detect_leave_input_files()
            self._company_combo.addItems([d for d, _ in self._leave_input_files])
        elif t["company"] == "ar_file":
            self._company_row.setVisible(True)
            self._ar_input_files = detect_ar_allowance_input_files()
            self._company_combo.addItems([d for d, _ in self._ar_input_files])
        elif t["company"] == "actuarial_file":
            self._company_row.setVisible(True)
            self._actuarial_input_files = detect_actuarial_input_files()
            self._company_combo.addItems([d for d, _, _ in self._actuarial_input_files])
        elif t["company"] == "cb_file":
            self._company_row.setVisible(True)
            self._cb_input_files = detect_cb_input_files()
            self._company_combo.addItems([d for d, _ in self._cb_input_files])
        else:
            self._company_row.setVisible(False)
        self._company_combo.blockSignals(False)

        # 시트 필터 (JS 자동화 전용)
        self._sheet_row.setVisible(t["company"] == "js")
        if t["company"] == "js":
            self._sheet_input.clear()

        # 분析번호 필터 (journal_analyzer 전용)
        self._task_row.setVisible(t.get("extra") == "task_filter")
        if t.get("extra") == "task_filter":
            self._task_input.clear()

        # 모드 선택 (sheet_splitter 전용)
        self._mode_row.setVisible(t["extra"] == "sheet_mode")

        # PDF 민감정보 삭제 옵션 — 규칙 파일 목록은 선택할 때마다 새로 읽음
        self._pdf_row.setVisible(t["extra"] == "pdf_opts")
        if t["extra"] == "pdf_opts":
            self._pdf_rules_combo.clear()
            rules = sorted(p.name for p in (ROOT / "workpaper_tools" / "pdf_redactor" / "rules").glob("*.xlsx")
                           if not p.name.startswith("~$"))
            self._pdf_rules_combo.addItems(rules or ["redact_rules.xlsx (최초 실행 시 생성)"])
            if "redact_rules.xlsx" in rules:
                self._pdf_rules_combo.setCurrentText("redact_rules.xlsx")

        # 단계 선택 (감리 지적사항 체크리스트 전용) — 회사 콤보는 단계에 따라 채움
        self._afc_row.setVisible(t["extra"] == "afc_step")
        if t["extra"] == "afc_step":
            self._on_afc_step_changed(self._afc_combo.currentIndex())

        # 결산월 선택 (리스 스케줄·감가상각 검증·퇴충 검증·연월차 검증 전용)
        self._fy_row.setVisible(t["company"] in ("lease_file", "dep_file", "sev_file", "leave_file", "ar_file", "cb_file"))

        # 반기 등 중간결산 검토 (리스 스케줄·감가상각 검증·퇴충 검증·연월차 검증 전용)
        self._interim_row.setVisible(t["company"] in ("lease_file", "dep_file", "sev_file", "leave_file", "ar_file", "cb_file"))
        if t["company"] not in ("lease_file", "dep_file", "sev_file", "leave_file", "ar_file", "cb_file"):
            self._interim_check.setChecked(False)
        self._cb_row.setVisible(t["company"] == "cb_file")

    def _on_afc_step_changed(self, idx: int):
        """체크리스트 단계에 맞춰 회사 콤보를 다시 채운다 (map=분석결과 파일 보유 회사, report=DB 매칭 회사)"""
        if idx < 0 or self._tool_list.currentRow() < 0:
            return
        if TOOLS[self._tool_list.currentRow()].get("extra") != "afc_step":
            return
        _, _, co_mode = AFC_STEPS[idx]
        self._company_combo.clear()
        if co_mode == "accounts":
            self._afc_account_files = detect_afc_account_files()
            self._company_combo.addItems([co for co, _ in self._afc_account_files])
        elif co_mode == "mapped":
            # 계정리스트가 있는 회사 중 매칭까지 끝난 회사만 (분석 대상 회사만 보이도록)
            mapped = set(detect_afc_mapped_companies())
            self._company_combo.addItems([co for co, _ in detect_afc_account_files() if co in mapped])
        self._company_row.setVisible(co_mode is not None)

    # ── 실행 ─────────────────────────────────────────────────────────────────

    def _run(self):
        idx = self._tool_list.currentRow()
        if idx < 0:
            return
        t = TOOLS[idx]

        cmd = list(t["cmd"])
        run_cwd = t["cwd"]

        # 회사명 인자 추가
        if t["company"] in ("js", "journal", "interest", "lease"):
            company = self._company_combo.currentText().strip()
            if not company:
                self._log_line("⚠  회사를 선택하세요.", "#FBBF24")
                return
            dedicated_script = (self._interest_company_scripts.get(company)
                                 if t["company"] == "interest" else None)
            if dedicated_script:
                # samdong처럼 journal_analyzer 분개장에서 직접 추출하는 회사 전용
                # 스크립트 — input 폴더/공용 스크립트를 안 쓰므로 회사명 인자도
                # 안 붙이고 스크립트 자체를 통째로 교체한다 (2026-09-08).
                cmd = ["python", str(dedicated_script)]
                run_cwd = str(dedicated_script.parent)
            elif t.get("extra") == "company_flag":
                cmd += ["--company", company]
            else:
                cmd.append(company)
        elif t["company"] == "afc":
            _, step_args, co_mode = AFC_STEPS[self._afc_combo.currentIndex()]
            cmd += step_args
            if co_mode == "accounts":
                co_idx = self._company_combo.currentIndex()
                if co_idx < 0 or not self._afc_account_files:
                    self._log_line("⚠  input_accounts 폴더에 계정명리스트(회사명.xlsx)를 먼저 넣으세요.", "#FBBF24")
                    return
                # 파일명을 회사명으로 넘겨 7번(report)의 회사 선택과 이름을 일치시킨다
                company, acc_file = self._afc_account_files[co_idx]
                cmd += ["--accounts", str(acc_file), "--company", company]
            elif co_mode == "mapped":
                company = self._company_combo.currentText().strip()
                if not company:
                    self._log_line("⚠  계정 매칭된 회사가 없습니다. 6번(계정 매칭)을 먼저 실행하세요.", "#FBBF24")
                    return
                cmd += ["--company", company]
        elif t["company"] == "optional_js":
            selected = self._company_combo.currentText()
            if not selected.startswith("(없음"):
                cmd += ["--company", selected]
        elif t["company"] == "lease_file":
            file_idx = self._company_combo.currentIndex()
            if file_idx < 0 or not self._lease_input_files:
                self._log_line("⚠  처리할 파일을 선택하세요.", "#FBBF24")
                return
            _, fname = self._lease_input_files[file_idx]
            cmd += ["--file", fname]
            fy_month = _FY_MONTH_BY_INDEX.get(self._fy_combo.currentIndex(), 12)
            if self._interim_check.isChecked():
                # 반기(1~6월) 검토: 결산월 6월 기준 스냅샷은 유지하되 당기 집계는 1~6월로 제한
                cmd += ["--fiscal-month", "6", "--interim"]
            elif fy_month in (6, 9):
                # 결산월 콤보에서 "6월/9월 결산" 선택 — 모두 12월 결산 법인의 중간결산 검토용
                # (같은 캘린더 연도의 1월~fy_month월 누적)이므로 동일하게 --interim으로 처리
                cmd += ["--fiscal-month", str(fy_month), "--interim"]
            else:
                cmd += ["--fiscal-month", str(fy_month)]
        elif t["company"] == "dep_file":
            file_idx = self._company_combo.currentIndex()
            if file_idx < 0 or not self._dep_input_files:
                self._log_line("⚠  처리할 파일을 선택하세요.", "#FBBF24")
                return
            _, fname = self._dep_input_files[file_idx]
            cmd += ["--file", fname]
            fy_month = _FY_MONTH_BY_INDEX.get(self._fy_combo.currentIndex(), 12)
            if self._interim_check.isChecked():
                # 반기(1~6월) 검토: 결산월은 12월 그대로, 계산기간만 6월까지로 앞당김
                cmd += ["--fiscal-month", "12", "--interim-month", "6"]
            elif fy_month in (6, 9):
                # 결산월 콤보에서 "6월/9월 결산" 선택 — 모두 12월 결산 법인의 중간결산 검토용
                # (결산월은 12월 그대로, 계산기간만 해당월까지로 앞당김 → 파일명에 _interim06/_interim09 부여)
                cmd += ["--fiscal-month", "12", "--interim-month", str(fy_month)]
            else:
                cmd += ["--fiscal-month", str(fy_month)]
        elif t["company"] == "sev_file":
            file_idx = self._company_combo.currentIndex()
            if file_idx < 0 or not self._sev_input_files:
                self._log_line("⚠  처리할 파일을 선택하세요.", "#FBBF24")
                return
            _, fname = self._sev_input_files[file_idx]
            cmd += ["--file", fname]
            fy_month = _FY_MONTH_BY_INDEX.get(self._fy_combo.currentIndex(), 12)
            if self._interim_check.isChecked():
                # 반기(1~6월) 검토: 결산월은 12월 그대로, 당기말 결산기준일만 6월말로 앞당김
                cmd += ["--fiscal-month", "12", "--interim-month", "6"]
            elif fy_month in (6, 9):
                # 결산월 콤보에서 "6월/9월 결산" 선택 — 모두 12월 결산 법인의 중간결산 검토용
                cmd += ["--fiscal-month", "12", "--interim-month", str(fy_month)]
            else:
                cmd += ["--fiscal-month", str(fy_month)]
        elif t["company"] == "leave_file":
            file_idx = self._company_combo.currentIndex()
            if file_idx < 0 or not self._leave_input_files:
                self._log_line("⚠  처리할 파일을 선택하세요.", "#FBBF24")
                return
            _, fname = self._leave_input_files[file_idx]
            cmd += ["--file", fname]
            fy_month = _FY_MONTH_BY_INDEX.get(self._fy_combo.currentIndex(), 12)
            if self._interim_check.isChecked():
                # 반기(1~6월) 검토: 결산월은 12월 그대로, 당기말 결산기준일만 6월말로 앞당김
                cmd += ["--fiscal-month", "12", "--interim-month", "6"]
            elif fy_month in (6, 9):
                # 결산월 콤보에서 "6월/9월 결산" 선택 — 모두 12월 결산 법인의 중간결산 검토용
                cmd += ["--fiscal-month", "12", "--interim-month", str(fy_month)]
            else:
                cmd += ["--fiscal-month", str(fy_month)]
        elif t["company"] == "ar_file":
            file_idx = self._company_combo.currentIndex()
            if file_idx < 0 or not self._ar_input_files:
                self._log_line("⚠  처리할 파일을 선택하세요.", "#FBBF24")
                return
            _, fname = self._ar_input_files[file_idx]
            cmd += ["--file", fname]
            fy_month = _FY_MONTH_BY_INDEX.get(self._fy_combo.currentIndex(), 12)
            if self._interim_check.isChecked():
                # 반기(1~6월) 검토: 결산월은 12월 그대로, 당기말 결산기준일만 6월말로 앞당김
                cmd += ["--fiscal-month", "12", "--interim-month", "6"]
            elif fy_month in (6, 9):
                # 결산월 콤보에서 "6월/9월 결산" 선택 — 모두 12월 결산 법인의 중간결산 검토용
                cmd += ["--fiscal-month", "12", "--interim-month", str(fy_month)]
            else:
                cmd += ["--fiscal-month", str(fy_month)]
        elif t["company"] == "actuarial_file":
            file_idx = self._company_combo.currentIndex()
            if file_idx < 0 or not self._actuarial_input_files:
                self._log_line("⚠  처리할 파일(계리보고서 PDF 또는 입력파일)을 선택하세요.", "#FBBF24")
                return
            _, opt, fname = self._actuarial_input_files[file_idx]
            cmd += [opt, fname]
        elif t["company"] == "cb_file":
            file_idx = self._company_combo.currentIndex()
            if file_idx < 0 or not self._cb_input_files:
                self._log_line("⚠  처리할 파일을 선택하세요.", "#FBBF24")
                return
            _, fname = self._cb_input_files[file_idx]
            cmd += ["--file", fname]
            cmd += ["--steps-per-year", "52" if self._cb_steps_combo.currentIndex() == 0 else "252"]
            put_opt = {1: "Y", 2: "N"}.get(self._cb_put_combo.currentIndex())
            if put_opt:
                cmd += ["--put-split", put_opt]
            call_opt = {1: "별도격자", 2: "W/WO총액교환"}.get(self._cb_call_combo.currentIndex())
            if call_opt:
                cmd += ["--call-method", call_opt]
            fy_month = _FY_MONTH_BY_INDEX.get(self._fy_combo.currentIndex(), 12)
            if self._interim_check.isChecked():
                # 반기(1~6월) 검토: 결산월은 12월 그대로, 당기말 결산기준일만 6월말로 앞당김
                cmd += ["--fiscal-month", "12", "--interim-month", "6"]
            elif fy_month in (6, 9):
                # 결산월 콤보에서 "6월/9월 결산" 선택 — 모두 12월 결산 법인의 중간결산 검토용
                cmd += ["--fiscal-month", "12", "--interim-month", str(fy_month)]
            else:
                cmd += ["--fiscal-month", str(fy_month)]

        # 시트 필터 인자 추가 (JS 자동화 전용)
        if t["company"] == "js":
            sheet_filter = self._sheet_input.text().strip()
            if sheet_filter:
                cmd += ["--sheet", sheet_filter]

        # 분析번호 필터 인자 추가 (journal_analyzer 전용)
        if t.get("extra") == "task_filter":
            task_text = self._task_input.text().strip()
            if task_text:
                task_nums = [s for s in task_text.replace(",", " ").split() if s.isdigit()]
                if task_nums:
                    cmd += ["--task"] + task_nums

        # 시트 분리 모드 인자 추가
        if t["extra"] == "sheet_mode":
            mode = "sheet" if self._mode_combo.currentIndex() == 0 else "col"
            cmd += ["--mode", mode]

        # PDF 민감정보 삭제 옵션 인자 추가
        if t["extra"] == "pdf_opts":
            if self._pdf_mode_combo.currentIndex() == 1:
                cmd += ["--scan"]
            cmd += ["--format", ("both", "pdf", "docx")[self._pdf_format_combo.currentIndex()]]
            if self._pdf_keep_img.isChecked():
                cmd += ["--keep-images"]
            rules = self._pdf_rules_combo.currentText()
            if rules.endswith(".xlsx"):
                cmd += ["--rules", str(Path("rules") / rules)]
            name_filter = self._pdf_file_input.text().strip()
            if name_filter:
                cmd += ["--file", name_filter]

        self._log_line(f"\n▶ 실행: {' '.join(cmd)}", "#60A5FA")

        self._process = QProcess(self)
        env = QProcessEnvironment.systemEnvironment()
        env.insert("PYTHONIOENCODING", "utf-8")
        env.insert("PYTHONUTF8", "1")
        # 파이프 출력은 기본이 블록 버퍼링이라 로그가 끝에 한꺼번에 나옴 → 즉시 출력되도록 해제
        env.insert("PYTHONUNBUFFERED", "1")
        self._process.setProcessEnvironment(env)
        self._process.setWorkingDirectory(run_cwd)
        self._process.readyReadStandardOutput.connect(self._on_stdout)
        self._process.readyReadStandardError.connect(self._on_stderr)
        self._process.finished.connect(self._on_finished)

        self._btn_run.setEnabled(False)
        self._btn_stop.setEnabled(True)

        self._start_time = time.monotonic()
        self._stage_text = ""
        self._busy_bar.setRange(0, 0)  # 진행 정보가 들어오기 전엔 '움직이는 막대'(불확정) 모드
        self._process.start(cmd[0], cmd[1:])
        if not self._process.waitForStarted(3000):
            self._log_line("✗ 프로세스를 시작할 수 없습니다.", "#F87171")
            self._start_time = None
            self._reset_buttons()
            return
        self._busy_timer.start()

    def _stop(self):
        if self._process and self._process.state() != QProcess.ProcessState.NotRunning:
            self._process.kill()
            elapsed = self._elapsed_str()
            self._log_line(f"■ 프로세스를 강제 종료했습니다.{elapsed}", "#FBBF24")

    # ── 프로세스 이벤트 ───────────────────────────────────────────────────────

    def _on_stdout(self):
        data = bytes(self._process.readAllStandardOutput()).decode("utf-8", errors="replace")
        self._log_line(data.rstrip(), "#D4D4D4")
        self._update_progress(data)

    def _on_stderr(self):
        data = bytes(self._process.readAllStandardError()).decode("utf-8", errors="replace")
        self._log_line(data.rstrip(), "#F87171")

    def _on_finished(self, exit_code: int, _):
        color = "#4ADE80" if exit_code == 0 else "#F87171"
        elapsed = self._elapsed_str()
        self._log_line(f"{'✓' if exit_code == 0 else '✗'}  종료 (exit {exit_code}){elapsed}", color)
        self._start_time = None
        self._reset_buttons()

    def _elapsed_str(self) -> str:
        if self._start_time is None:
            return ""
        return f"  [소요시간: {format_elapsed(time.monotonic() - self._start_time)}]"

    def _reset_buttons(self):
        self._btn_run.setEnabled(True)
        self._btn_stop.setEnabled(False)
        self._busy_timer.stop()
        self._busy_row.setVisible(False)

    def _update_progress(self, data: str):
        """하위 스크립트 출력에서 [i/N] 항목 진행·[k/K] 단계를 읽어 진행 표시줄에 반영"""
        for line in data.splitlines():
            m = _ITEM_PROGRESS_RE.match(line)
            if m:
                cur, total = int(m.group(1)), int(m.group(2))
                if total > 0:
                    self._busy_bar.setRange(0, total)
                    self._busy_bar.setValue(min(cur, total))
                    self._busy_bar.setFormat(f"{cur}/{total}건 (%p%)")
                continue
            m = _STAGE_PROGRESS_RE.match(line.strip())
            if m:
                self._stage_text = f"[{m.group(1)}/{m.group(2)}] {m.group(3)}".strip()
                # 항목 단위 진행이 없는 단계(저장·재저장 등)는 불확정 막대로 전환
                if not m.group(3).startswith("데이터 주입"):
                    self._busy_bar.setRange(0, 0)
        self._on_busy_tick()

    def _on_busy_tick(self):
        if self._start_time is None:
            return
        elapsed = time.monotonic() - self._start_time
        if elapsed < BUSY_NOTICE_SEC:
            return
        text = f"⏳ 작업 중입니다... 경과 {format_elapsed(elapsed)} (오류가 나면 로그에 빨간색으로 표시됩니다)"
        if self._stage_text:
            text += f"\n현재 단계: {self._stage_text}"
        self._busy_label.setText(text)
        self._busy_row.setVisible(True)

    def _log_line(self, text: str, color: str = "#D4D4D4"):
        self._log.moveCursor(QTextCursor.MoveOperation.End)
        self._log.setTextColor(QColor(color))
        self._log.insertPlainText(text + "\n")
        self._log.moveCursor(QTextCursor.MoveOperation.End)


# ──────────────────────────────────────────────────────────────────────────────

def main():
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    win = Launcher()
    win.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
