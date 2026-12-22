#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
journal_analyzer/main_analyzer.py  v3
analysis.py 20개 분석 메뉴 — DataFrame 반환 방식

폴더 구조:
  journal_analyzer/
  ├── main_analyzer.py
  └── {company}/
      ├── task_list_{company}.xlsx      ← 실행 제어 + 파라미터
      ├── data/
      │   ├── current/                  ← 당기 분개장 (csv/xlsx)
      │   └── previous/                 ← 전기 분개장 (csv/xlsx)
      └── results/                      ← 분석 결과 저장

task_list 파라미터 시트 규격:
  거래처비교   : 계정과목 / 금액열(차변·대변·both) / 실행여부
  벤포드분석   : 계정과목 / 금액열 / 실행여부
  일자차이분석 : 기준일수 / 실행여부
  상대계정분석 : 계정과목 / 금액열 / 실행여부
  키워드검색   : 키워드 / 실행여부
  라운드넘버   : 계정과목 / 금액열(차변·대변·both) / 최소금액 / 실행여부
  특수관계자   : 거래처명 / 실행여부
  자산부채교차 : 구분(자산·부채) / 계정과목 / 실행여부
  매출비용교차 : 구분(매출·비용) / 계정과목 / 실행여부
  심층분석     : 계정과목 / 개수 / 금액열(차변·대변·both) / 실행여부
  감사샘플링   : 계정과목 / 실행여부 / 시작일 / 종료일 / 샘플링방법(MUS·체계적·무작위·금액상위) /
                 금액타입 / 샘플크기 / 통계표사용 / 신뢰수준 / 허용왜곡표시 / 예상왜곡표시 /
                 이상거래포함 / 개별유의금액
  AI계정별분석_실행 : 계정과목 / 실행여부 / 샘플링비율 / 최소·최대건수 / 금액상위·최신·이상치·월별·랜덤
                      / 중점검토사항  (Gemini 호출 → '결과' 시트 하나)
  감가상각_평가손익분석 : 계정과목 / 금액열 / 그룹기준열 / 실행여부 / 비고
      (8번 상대계정분석과 동일 로직 — 감가상각비/외화환산손익/평가손익/대손상각비 등
       손익 계정의 상대계정(자산 누계액 등) 금액을 전표 단위로 매칭해 추출. (Phase 1)
       같은 task_list에 '감가상각_유형자산롤포워드' 시트가 있으면 Phase 2도 함께 실행:
  감가상각_유형자산롤포워드 : 유형자산계정명 / 감가상각누계액계정명 / 대체상대계정 /
                              취득원가_수동조정 / 상각누계액_수동조정 / 실행여부
      (유형자산계정별 취득원가·감가상각누계액 기초/당기증가/당기감소/기말 롤포워드.
       당기 감가상각비는 Phase 1의 상대_감가상각* 매칭 결과에서 가져옴.
       기초잔액은 data/previous의 전기 계정별_거래처별명세 파일이 있는 회사만 채워짐.
       대체상대계정: 다른 유형자산으로 계정대체(예: 건물→투자부동산_건물, 건설중인자산→
       본계정)가 있는 경우 그 상대쪽 유형자산계정명을 적으면, 전표 매칭으로 당기증가/
       당기감소를 '대체'분과 '기타'분으로 분리 표시함. 콤마로 여러 개 지정 가능
       (예: 건물 행 = "건설중인자산,투자부동산_건물" — 건설중인자산에서 들어오고
       투자부동산_건물로 나가는 두 방향을 동시에 잡음). 없으면 비워둠.
       수동조정 2종: 전표 매칭으로 못 잡는 잔여 차이(상각누계액_미매칭차이 컬럼 참고)를
       감사인이 직접 확인 후 숫자로 입력하면 기말잔액 계산에 반영됨. 기본 0.)
       같은 task_list에 '유형자산_처분손익' 시트가 있으면 Phase 3도 함께 실행:
  유형자산_처분손익 : 처분이익계정명 / 처분손실계정명 / 실행여부
      (처분이익·처분손실 계정이 등장한 전표(전표그룹키)마다 같은 전표의 유형자산
       취득원가·감가상각누계액(감가상각_유형자산롤포워드 시트의 계정 쌍 기준)을
       찾아 처분 건별로 한 줄씩 유형자산_처분손익명세 시트를 만든다. 장부가액=
       취득원가_처분분-감가상각누계액_처분분, 처분가액(역산)=장부가액+처분손익.
       한계: 개별 자산이 아닌 계정과목×전표 단위로만 구분됨 — 한 전표에 여러
       자산을 묶어 처분하면 그 전표 전체가 한 줄로 잡힘.)
  거래처분석   : 작업명 / 계정과목 / 거래처명 / 적요(빈칸=조건 없음) / 금액열(차변·대변·both) / 실행여부 / 표시방식(통합·분리, 빈칸=통합)
  계정별상세내역 : 계정과목 / 금액유형(차변·대변·both) / 실행여부 / 표시방식(통합·분리, 빈칸=통합)
  벤포드이탈   : 계정과목 / 금액열 / 임계값 / 최대건수 / 실행여부
  부가세신고대사(29) : 구분(매출·매출세액·매입세액) / 계정과목 / 실행여부 / 허용차이 / 비고
      (실행여부 Y 행이 없으면 계정명으로 자동 추정. 자료는 data/vat — 부가세신고요약.xlsx(없으면
       자동 생성)와 홈택스 전자세금계산서 목록 엑셀. 상세는 analyze_vat_reconciliation 위 주석)

4번(데이터개요) 부가 기능 — 계정별원장 기초/기말잔액표:
  분석대상 당기=data/current, 전기=data/previous, 전체=당기·전기 시트를 따로('전기_' 접두어).
  data/current 폴더에 파일명에 '계정별원장'이 들어간 xlsx가 있으면(파라미터 불필요,
  회사 무관 자동 감지), 4번 실행 시 '계정별원장_잔액표' 시트를 추가로 만든다.
  시트 1개 = 계정 1개(예: '0_당좌예금(10200)') 형식을 전제로 시트명 앞의 순번 접두어와
  뒤의 '(계정코드)' 접미어를 정규식으로 제거해 계정명을 뽑는다.
  각 시트에서 적요란이 '전기이월'/'기초잔액'인 행(공백·대괄호 제거 후 비교)의
  차변/대변 금액을 기초잔액으로, '월계'/'누계'/'합계' 소계 행은 제외하고 나머지
  실제 거래행의 차변합계·대변합계를 구한 뒤, 자산/비용 성격(기초+차변-대변)과
  부채/자본/수익 성격(기초-차변+대변) 두 계산식 중 원장의 마지막 행 잔액과 일치하는
  쪽으로 구분을 자동 판정한다(수기 계정과목표 매핑 불필요). 둘 다 불일치하면
  '검증필요'로 표시.

실행:  python main_analyzer.py sejoong
"""

# =============================================================================
# 0. Imports & 상수
# =============================================================================
import sys, os, glob, re, io, argparse, warnings, unicodedata

# Windows 터미널 한글 깨짐 방지 (cp949 → UTF-8 강제)
if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
if hasattr(sys.stderr, 'reconfigure'):
    sys.stderr.reconfigure(encoding='utf-8', errors='replace')
import pandas as pd
import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils.dataframe import dataframe_to_rows

warnings.filterwarnings('ignore', category=pd.errors.DtypeWarning)

BASE_DIR          = os.path.dirname(os.path.abspath(__file__))
TASK_MASTER_SHEET = '분석목록'

# .env 로드 (GEMINI_API_KEY 등 — 프로젝트 루트 기준)
from dotenv import load_dotenv
load_dotenv(os.path.join(BASE_DIR, '..', '.env'))

# 컬럼명 상수
COL_DATE       = '전표일자'
COL_JOURNAL_ID = '전표번호'
COL_ACCOUNT    = '계정명'
COL_CLIENT     = '거래처명'
COL_DESC       = '적요'
COL_DEBIT      = '차변'
COL_CREDIT     = '대변'
COL_EMPLOYEE   = '사원명'

# 전표 단위 매칭용 그룹키 (전표일자+전표번호 결합).
# 일부 회사(예: kyungnam)는 전표번호가 전표일자별로 재사용되는 일별 순번이라
# 전표번호 단독으로는 "같은 전표"를 유일하게 특정할 수 없다 (2026-08-12 발견).
# 상대계정/대체 매칭처럼 "같은 전표에 속한 거래" 판정이 필요한 로직은
# 전표번호 대신 이 컬럼을 사용한다. 화면 표시용 전표번호(COL_JOURNAL_ID)는 그대로 둔다.
COL_JOURNAL_KEY = '전표그룹키'
# 4번 TB_TO_GL_TEST 전용 선택적 컬럼 — 회사별 preprocess.py가 세목 계정명 위에 원장 단위
# 상위계정명을 채워두면(예: ds-eco) TB 대사만 이 이름으로 합산한다. 없으면 계정명 그대로.
COL_TB_PARENT = '상위계정명'

# 22번(은행조회서완전성) 전용 선택적 컬럼 — 회사별 preprocess.py가 채워두면(예: samdong의
# 관리항목2) 거래처명 대신 이 컬럼에서 금융기관명을 추출한다. 없으면 거래처명 사용(기존 동작)
FI_SOURCE_COL = '금융기관명_원본'

# 20번(잔액증감)·28번 거래액 전용 선택적 컬럼 — 회사별 preprocess.py가 True로 표시한 행은
# 전기명세 기초잔액을 당기 분개장으로 다시 들여온 '기초 이관' 전표라 당기 증감에서 뺀다
# (sejoong: 1/1 「정보기술 26년 기초가액 이관_*」 — 빼지 않으면 기초+증가로 이중계상, 2026-12-15).
# 다른 메뉴(4번 TB 대사 등)는 원장과 맞춰야 하므로 이 행을 그대로 쓴다. 컬럼이 없으면 기존 동작.
COL_OPENING_TRANSFER = '기초이관'

# 20번 task_list 선택 열 — 분개장 계정명과 전기명세 계정명이 다를 때 전기명세 쪽 이름을 적는다.
# 채우면 기초잔액을 이 이름으로 정확히 찾는다(부분일치 시트로 넘어가지 않음). 비우면 기존 동작.
COL_PREV_ACCT_NAME = '전기명세_계정명'

# 분석 상수
BENFORD_MIN_ROWS        = 5
BENFORD_PROBS           = {1:0.301,2:0.176,3:0.125,4:0.097,5:0.079,6:0.067,7:0.058,8:0.051,9:0.046}
DEFAULT_BENFORD_TARGETS = [('복리후생비','차변'),('접대비','차변'),('여비교통비','차변')]
DEFAULT_KEYWORDS        = ['상품권','접대','가수금','선물','회식','결산수정','비자금','가지급','리베이트','현금']
MASK_TARGET_COLS        = ['적요','관리항목4','비고','내용']
GLOBAL_SAFE_MAP: dict   = {}
_CLIENT_COUNTER         = 1
_COMPANY_DIR            = None


# =============================================================================
# 1. 유틸 함수
# =============================================================================

def _nv(val, blank_vals=('(전체)','nan','none','')) -> str:
    s = str(val).strip()
    return '' if s.lower() in blank_vals else s

def _safe_float(val, default: float) -> float:
    try:
        f = float(val)
        return default if pd.isna(f) else f
    except (TypeError, ValueError):
        return default

def get_first_digit(number):
    try:
        s = str(abs(int(number)))
        return int(s[0]) if s[0] != '0' else 0
    except Exception:
        return 0

def _has_expected_columns(df):
    cols = [str(c).strip() for c in df.columns]
    keywords = ('차변','대변','계정','전표일자','거래처','전표번호','적요')
    return any(any(kw in c for kw in keywords) for c in cols)

def _read_excel_with_header_detection(path, dtype_map=None):
    dtype_map = dtype_map or {}
    for header_row in range(3):
        try:
            trial = pd.read_excel(path, engine='openpyxl', header=header_row, dtype=dtype_map)
            if trial.empty or len(trial.columns) < 2:
                continue
            if _has_expected_columns(trial):
                return trial, header_row
        except Exception:
            continue
    df = pd.read_excel(path, engine='openpyxl', dtype=dtype_map)
    return df, 0


def _load_with_parquet_cache(path: str, dtype_map: dict = None) -> tuple:
    """Excel 파일을 읽되, Parquet 캐시가 최신이면 캐시에서 빠르게 로드."""
    dtype_map = dtype_map or {}
    cache_dir = os.path.join(os.path.dirname(os.path.dirname(path)), 'cache')
    cache_name = os.path.splitext(os.path.basename(path))[0] + '.parquet'
    cache_path = os.path.join(cache_dir, cache_name)

    if os.path.isfile(cache_path) and os.path.getmtime(cache_path) >= os.path.getmtime(path):
        print(f'     ⚡ 캐시 로드: {cache_name}', flush=True)
        df = pd.read_parquet(cache_path)
        for col, dt in dtype_map.items():
            if col in df.columns:
                df[col] = df[col].astype(dt)
        return df, 0

    df, header_row = _read_excel_with_header_detection(path, dtype_map)
    try:
        os.makedirs(cache_dir, exist_ok=True)
        df.to_parquet(cache_path, index=False)
        print(f'     💾 캐시 저장: {cache_name}', flush=True)
    except Exception as e:
        print(f'     ⚠️ 캐시 저장 실패: {e}', flush=True)
    return df, header_row

def _normalize_account_for_match(s):
    s = str(s)
    for full, half in [('（','('),('）',')'),('⦅','('),('⦆',')'),
                       ('﹙','('),('﹚',')'),('【','('),('】',')')]:
        s = s.replace(full, half)
    s = s.replace(' ',' ').replace('＆','&')
    s = re.sub(r'\s+','',s)
    s = re.sub(r'[()（）]+','',s)
    s = s.replace('권','').lower()
    return s

def _account_match_exact(acct_series, acct_str):
    """정규화 후 완전일치만 인정(startswith/contains/양방향부분매칭 폴백 없음).
    유형자산 롤포워드(_period_sum/_transfer_amount)처럼 '이 계정에 해당 기간 거래가
    없으면 0이 맞는' 정밀 조회에 사용 — _account_match_flexible()의 폴백 단계가
    당기 거래가 전혀 없는 계정(예: '건물'이 이번 기간 취득/처분 없음)을 다른 계정
    (건물관리비, 감가상각누계액(시설장치) 등)으로 잘못 대체해버리는 문제 방지
    (2026-09-01, blue sky 지적으로 발견 — 상세는 _depreciation_rollforward 주석 참고)."""
    acct_str = str(acct_str).strip()
    if not acct_str:
        return pd.Series(False, index=acct_series.index)
    norm_series = acct_series.fillna('').astype(str).apply(_normalize_account_for_match)
    norm_user   = _normalize_account_for_match(acct_str)
    return norm_series == norm_user


def _account_match_flexible(acct_series, acct_str, allow_reverse=True):
    """allow_reverse=False: 마지막 양방향 부분문자열 폴백을 끈다. '대손상각비-외상매출금'처럼
    해당 기간 거래가 없는 계정이 이름 안에 든 다른 계정('외상매출금')으로 대체되는 것 방지
    (2026-11-05 samdong 25번 — 판관비 시트에 외상매출금 금액이 들어갔음)."""
    acct_str = str(acct_str).strip()
    if not acct_str:
        return pd.Series(False, index=acct_series.index)
    norm_series = acct_series.fillna('').astype(str).apply(_normalize_account_for_match)
    norm_user   = _normalize_account_for_match(acct_str)
    # 정확 일치를 먼저 시도 — "건물" 검색 시 "건물관리비" 오매칭 방지
    mask = norm_series == norm_user
    if mask.any(): return mask
    mask = norm_series.str.startswith(norm_user)
    if mask.any(): return mask
    mask = norm_series.str.contains(re.escape(norm_user), na=False, regex=True, case=False)
    if mask.any() or not allow_reverse: return mask
    def _row(val):
        nv = _normalize_account_for_match(str(val) if pd.notna(val) else '')
        if not nv: return False
        return norm_user in nv or nv in norm_user
    mask = acct_series.fillna('').apply(_row)
    if mask.any():
        # 정확/시작/포함 매칭 실패 후 양방향 부분문자열로만 걸린 경우 —
        # 의도한 계정이 아닌 다른 계정을 잘못 물어올 위험이 있어 경고 (2026-09-01)
        matched = sorted(acct_series[mask].astype(str).unique().tolist())
        print(f'    [경고] "{acct_str}" 정확한 계정명을 찾지 못해 유사매칭으로 대체됨 → {matched} — 매칭 결과 검토 필요')
    return mask

def _to_numeric_amount(series):
    s = series.astype(str).str.strip()
    s = s.str.replace(',','',regex=False).str.replace(' ','',regex=False)
    s = s.str.replace(r'^#+$','0',regex=True)
    # (금액) 형식 음수 → -금액 변환 (한국 ERP 음수 표기 방식)
    s = s.str.replace(r'^\((\d+(?:\.\d+)?)\)$', r'-\1', regex=True)
    return pd.to_numeric(s, errors='coerce').fillna(0)

def _normalize_date_journal_columns(df):
    df.columns = [str(c).strip() for c in df.columns]
    if COL_DATE not in df.columns:
        for c in df.columns:
            if c in ('일자','전표일자','전표일','거래일자','적요일자'):
                df = df.rename(columns={c: COL_DATE}); break
    if COL_JOURNAL_ID not in df.columns:
        for c in df.columns:
            if c in ('전표등록번호','전표번호','전표NO','전표 no'):
                df = df.rename(columns={c: COL_JOURNAL_ID}); break
    if COL_CLIENT not in df.columns:
        for c in df.columns:
            if c in ('거래처명','거래처','상대거래처','거래처명칭'):
                df = df.rename(columns={c: COL_CLIENT}); break
    if COL_ACCOUNT not in df.columns:
        for c in df.columns:
            if c in ('계정명','계정과목','계정','과목'):
                df = df.rename(columns={c: COL_ACCOUNT}); break
    return df

def _normalize_debit_credit_columns(df):
    df.columns = [str(c).strip() for c in df.columns]
    # 중복 컬럼명이 있으면 df[col]이 DataFrame을 반환해 오류 → 중복 제거
    if df.columns.duplicated().any():
        df = df.loc[:, ~df.columns.duplicated(keep='first')]
    debit_cols = [c for c in df.columns if '차변' in c]
    if debit_cols:
        for c in debit_cols: df[c] = _to_numeric_amount(df[c])
        primary = COL_DEBIT if COL_DEBIT in debit_cols else debit_cols[0]
        df[COL_DEBIT] = df[primary].copy()
        for c in debit_cols:
            if c != COL_DEBIT:
                df[COL_DEBIT] = df[COL_DEBIT].fillna(df[c])
                df = df.drop(columns=[c], errors='ignore')
    credit_cols = [c for c in df.columns if '대변' in c and c != COL_DEBIT]
    if credit_cols:
        for c in credit_cols: df[c] = _to_numeric_amount(df[c])
        primary = COL_CREDIT if COL_CREDIT in credit_cols else credit_cols[0]
        df[COL_CREDIT] = df[primary].copy()
        for c in credit_cols:
            if c != COL_CREDIT:
                df[COL_CREDIT] = df[COL_CREDIT].fillna(df[c])
                df = df.drop(columns=[c], errors='ignore')
    return df

def _preprocess_df(df):
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    # 공백 제거 후 중복 컬럼 발생 시(예: CSV+xlsx concat) 첫 번째 열만 유지
    if df.columns.duplicated().any():
        df = df.loc[:, ~df.columns.duplicated(keep='first')]
    df = _normalize_date_journal_columns(df)
    df = _normalize_debit_credit_columns(df)
    if COL_DATE in df.columns:
        ser = df[COL_DATE]
        try:
            num = pd.to_numeric(ser, errors='coerce')
            if num.notna().sum() > len(ser) * 0.5:
                ser = num.fillna(0).astype('int64').astype(str)
                df[COL_DATE] = pd.to_datetime(ser, format='%Y%m%d', errors='coerce')
            else:
                df[COL_DATE] = pd.to_datetime(ser, errors='coerce')
        except Exception:
            df[COL_DATE] = pd.to_datetime(ser, errors='coerce')
    if COL_DEBIT  in df.columns: df[COL_DEBIT]  = _to_numeric_amount(df[COL_DEBIT])
    if COL_CREDIT in df.columns: df[COL_CREDIT] = _to_numeric_amount(df[COL_CREDIT])
    reg_names = ['등록일자','등록일','작성일자','작성일','생성일자','생성일','입력일자','입력일']
    for col in df.columns:
        if any(n in str(col).strip() for n in reg_names):
            try:
                ser_r = df[col]
                num_r = pd.to_numeric(ser_r, errors='coerce')
                if num_r.notna().sum() > len(ser_r) * 0.5:
                    df[col] = pd.to_datetime(num_r.fillna(0).astype('int64').astype(str), format='%Y%m%d', errors='coerce')
                else:
                    df[col] = pd.to_datetime(ser_r, errors='coerce', format='mixed')
            except Exception:
                df[col] = pd.to_datetime(df[col], errors='coerce', format='mixed')
            break

    # 전표 단위 매칭용 그룹키: 전표일자+전표번호 결합 (전표번호 단독 재사용 대응)
    # 회사별 preprocess.py 가 이미 전표그룹키를 만들어뒀으면 존중하고 덮어쓰지 않는다
    # (예: sejoong은 전표번호 자체가 손상돼 있어 항번호 리셋 기반으로 별도 재구성함)
    if COL_JOURNAL_KEY not in df.columns and COL_DATE in df.columns and COL_JOURNAL_ID in df.columns:
        date_str = df[COL_DATE].dt.strftime('%Y%m%d').fillna('nodate')
        df[COL_JOURNAL_KEY] = date_str + '_' + df[COL_JOURNAL_ID].fillna('').astype(str).str.strip()

    return df

def _get_gubun_col(df):
    for c in df.columns:
        if str(c).strip() == '구분': return c
    return None

def get_safe_client_name(real_name):
    global _CLIENT_COUNTER
    if pd.isna(real_name) or str(real_name).strip() == '': return '(미기재)'
    real_name = str(real_name).strip()
    if real_name in GLOBAL_SAFE_MAP: return GLOBAL_SAFE_MAP[real_name]
    alias = f'Client_{_CLIENT_COUNTER:03d}'
    GLOBAL_SAFE_MAP[real_name] = alias
    _CLIENT_COUNTER += 1
    return alias

# 숫자(하이픈 포함) 연속열 중 숫자가 10자리 이상이면 계좌·카드·전화·주민번호로 보고 마스킹.
# 예전엔 \b 경계를 써서 '#01032609094통신비'처럼 숫자가 한글에 붙어 있으면(한글도 \w라
# 경계가 안 생김) 그대로 새어 나갔다(2026-10-22 samdong 적요에서 발견) → 숫자/하이픈
# 기준 경계로 변경. 8자리 일자(20251231)·콤마 금액은 대상 아님.
_SENSITIVE_NUM_RE = re.compile(r'(?<![\d-])\d[\d-]{8,}\d(?![\d-])')

def mask_sensitive_info(text):
    if not isinstance(text, str):
        text = str(text) if text is not None else ''
        if text == '': return text
    def _mask(m):
        s = m.group()
        if sum(ch.isdigit() for ch in s) < 10:
            return s
        return s[:4] + '****' + s[-4:]
    return _SENSITIVE_NUM_RE.sub(_mask, text)

def _related_party_pattern(party):
    p = str(party).strip()
    if p.startswith('(주)'): return r'(?:\(주\))?' + re.escape(p[3:])
    return re.escape(p)

def draw_benford_chart(account_name, direction, actual_probs, benford_probs):
    try:
        plt.rc('font', family='Malgun Gothic')
        plt.rcParams['axes.unicode_minus'] = False
        digits = range(1, 10)
        plt.figure(figsize=(10, 6))
        plt.plot(digits, [benford_probs[d]*100 for d in digits],
                 color='red', marker='o', linestyle='--', label='벤포드 법칙')
        plt.bar(digits, [actual_probs.get(d,0.0)*100 for d in digits],
                color='skyblue', alpha=0.7, label=f'실제 ({account_name})')
        plt.title(f'벤포드 분석: {account_name} ({direction})')
        plt.legend(); plt.grid(axis='y', linestyle='--', alpha=0.5)
        buf = io.BytesIO()
        plt.savefig(buf, format='png'); plt.close(); buf.seek(0)
        return buf
    except Exception:
        return None

def draw_general_ledger_chart(sheet_label, result_df):
    """총계정원장 분석용: 월별 트렌드(선) + 월별 거래건수(막대) 차트를 한 이미지로 생성."""
    try:
        plot_df = result_df[result_df['월'] != '합  계'].reset_index(drop=True)
        if plot_df.empty:
            return None
        x = plot_df['월'].astype(str)

        amt_cols = [c for c in plot_df.columns if c.endswith('차변합계') or c.endswith('대변합계')]
        cnt_cols = [c for c in plot_df.columns if c.endswith('차변건수') or c.endswith('대변건수')]
        if not amt_cols and not cnt_cols:
            return None

        plt.rc('font', family='Malgun Gothic')
        plt.rcParams['axes.unicode_minus'] = False
        palette = ['#3B82F6', '#10B981', '#F59E0B', '#EF4444', '#8B5CF6', '#EC4899']

        fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(10, 10))

        for i, col in enumerate(amt_cols):
            ax1.plot(x, plot_df[col], marker='o', color=palette[i % len(palette)], label=col)
        ax1.set_title(f'월별 트렌드 분석: {sheet_label} (단위: 천원)')
        ax1.axhline(0, color='#999999', linewidth=0.8)
        ax1.legend(); ax1.grid(axis='both', linestyle='--', alpha=0.4)
        ax1.ticklabel_format(style='plain', axis='y')  # 1e10 같은 과학적 표기법 방지
        from matplotlib.ticker import FuncFormatter
        ax1.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f'{v/1000:,.0f}'))

        n = len(cnt_cols) or 1
        idx = list(range(len(x)))
        width = 0.8 / n
        for i, col in enumerate(cnt_cols):
            offset = (i - (n - 1) / 2) * width
            ax2.bar([v + offset for v in idx], plot_df[col], width,
                    color=palette[i % len(palette)], label=col)
        ax2.set_xticks(idx); ax2.set_xticklabels(x)
        ax2.set_title(f'월별 거래 건수: {sheet_label}')
        ax2.legend(); ax2.grid(axis='y', linestyle='--', alpha=0.4)

        plt.tight_layout()
        buf = io.BytesIO()
        plt.savefig(buf, format='png', dpi=110)
        plt.close(fig)
        buf.seek(0)
        return buf
    except Exception:
        return None


def _safe_sheet(name, max_len=31):
    s = re.sub(r'[\\/*?:\[\]]', '', str(name).strip())
    return s[:max_len]


# =============================================================================
# 2. 회사별 전용 전처리 모듈 동적 로드
# =============================================================================

def _apply_company_preprocess(df: pd.DataFrame, company_name: str) -> pd.DataFrame:
    """
    journal_analyzer/{company}/preprocess.py 가 존재하면 동적으로 임포트하여
    preprocess(df) 함수를 실행한다. 파일이 없으면 df 를 그대로 반환한다.

    규약
    ----
    각 회사 preprocess.py 는 반드시 아래 시그니처를 가져야 한다.
      def preprocess(df: pd.DataFrame) -> pd.DataFrame
    """
    import importlib.util

    module_path = os.path.join(BASE_DIR, company_name, 'preprocess.py')
    if not os.path.isfile(module_path):
        return df   # 전처리 모듈 없음 → 범용 로직으로 진행

    spec   = importlib.util.spec_from_file_location(f'{company_name}.preprocess', module_path)
    module = importlib.util.module_from_spec(spec)
    try:
        spec.loader.exec_module(module)
    except Exception as e:
        print(f'  [전처리 모듈 로드 오류] {company_name}/preprocess.py — {e}')
        return df

    fn = getattr(module, 'preprocess', None)
    if not callable(fn):
        print(f'  [경고] {company_name}/preprocess.py 에 preprocess() 함수가 없습니다.')
        return df

    print(f'  [전처리] {company_name}/preprocess.py 적용 중...')
    return fn(df)


def _run_company_converter(company_name: str) -> None:
    """
    journal_analyzer/{company}/convert_journal.py 가 있으면 분개장 로드 전에 main()을 실행한다
    (2026-11-16, jymts: 인쇄양식 분개장·원장을 엔진용 표로 바꾸는 변환을 깜빡하면 당기 금액이
    빠진 결과가 조용히 나오던 문제). 파일 없는 회사는 아무것도 하지 않음 → 타사 결과 불변.
    변환이 실패(합계 불일치 등)하거나 0이 아닌 값을 돌려주면 잘못된 데이터로 분석하지 않도록 중단.
    """
    import importlib.util

    module_path = os.path.join(BASE_DIR, company_name, 'convert_journal.py')
    if not os.path.isfile(module_path):
        return
    print(f'\n[원본 변환] {company_name}/convert_journal.py 실행')
    spec   = importlib.util.spec_from_file_location(f'{company_name}.convert_journal', module_path)
    module = importlib.util.module_from_spec(spec)
    try:
        spec.loader.exec_module(module)
        rc = module.main()
    except Exception as e:
        print(f'[오류] 원본 변환 실패 — 분석을 중단합니다: {e}')
        sys.exit(1)
    if rc:
        print(f'[오류] 원본 변환 실패(반환값 {rc}) — 분석을 중단합니다.')
        sys.exit(1)


# =============================================================================
# 3. 데이터 로드 (data/current → 당기, data/previous → 전기)
# =============================================================================

def load_data(company_dir: str) -> pd.DataFrame:
    dtype_map   = {COL_JOURNAL_ID: str}
    current_dir  = os.path.join(company_dir, 'data', 'current')
    previous_dir = os.path.join(company_dir, 'data', 'previous')
    all_dfs = []

    def _read(path, fname):
        ext = os.path.splitext(path)[1].lower()
        try:
            if ext == '.csv':
                print(f'     📂 CSV: {fname}', flush=True)
                for enc in ['utf-8','cp949','utf-16','euc-kr','latin-1']:
                    try:
                        out = pd.read_csv(path, encoding=enc, dtype=dtype_map)
                        print(f'     ✅ {len(out)}행', flush=True)
                        return out
                    except UnicodeDecodeError:
                        continue
            elif ext == '.xlsx':
                print(f'     📂 엑셀: {fname}', flush=True)
                out, h = _load_with_parquet_cache(path, dtype_map)
                if h > 0: print(f'     ℹ️ 헤더: {h+1}행', flush=True)
                print(f'     ✅ {len(out)}행', flush=True)
                return out
        except Exception as e:
            print(f'     ⚠️ 로드 실패: {fname} — {e}', flush=True)
        return None

    for label, dir_path in [('당기', current_dir), ('전기', previous_dir)]:
        if not os.path.isdir(dir_path):
            print(f'   ℹ️ 폴더 없음 ({label}): {dir_path}')
            continue
        for f in sorted(os.listdir(dir_path)):
            if not (f.endswith('.csv') or f.endswith('.xlsx')): continue
            if f.startswith('~$'): continue
            if '계정별원장' in f:
                print(f'   ℹ️ 계정별원장 파일은 분개장 로드에서 제외 (4번 메뉴 잔액표 전용): {f}')
                continue
            if '매핑' in f:
                # 20번 거래처 매핑 파일(analyze_balance_movement가 따로 읽음) — 분개장에
                # 섞이면 금액 없는 행이 전기 행수에 들어갔다(sejoong 1,299행, 2026-12-15)
                print(f'   ℹ️ 거래처 매핑 파일은 분개장 로드에서 제외 (20번 메뉴 전용): {f}')
                continue
            if '명세' in f or '거래처별' in f:
                # 전기 계정별_거래처별_명세 파일(_find_prev_detail_file이 20번 등에서
                # 별도로 읽음)이 여기 걸리면 첫 시트만 분개장에 섞여 들어가 컬럼이
                # 오염된다 — 예: samdong은 이 파일의 '외상매출금' 시트에 있는
                # '거래처명' 컬럼이 분개장에 끼어들어, preprocess.py의 "거래처명 없으면
                # 관리항목1로 채운다" 폴백이 (이미 컬럼이 존재한다는 이유로) 실행되지
                # 않아 진짜 분개장 행의 거래처명이 전부 빈 값으로 남는 사고가 있었다
                # (2026-09-08 발견).
                print(f'   ℹ️ 전기명세 파일은 분개장 로드에서 제외 (20번 메뉴 등 전용): {f}')
                continue
            df = _read(os.path.join(dir_path, f), f)
            if df is not None and not df.empty:
                df['구분'] = label
                all_dfs.append(df)
                print(f'   📂 [{label}] {f} ({len(df)}행)')

    if not all_dfs: return None
    return pd.concat(all_dfs, axis=0, ignore_index=True)


# =============================================================================
# 3. 분석 함수 (2~19번)
#    시그니처: (df: DataFrame, params_list: list[dict]) → DataFrame | dict[str, DataFrame]
#    dict 반환 시 키 = 시트명
# =============================================================================

# ── 2. 거래처 전기/당기 비교 ──────────────────────────────────────────────────
def _client_comparison_top_n(result: pd.DataFrame, sub: pd.DataFrame, top_n: int,
                             acct: str, unit_col) -> pd.DataFrame:
    """2번 거래처비교 결과를 (단위별) 당기금액 상위 top_n 거래처 + 소계/기타/합계 행으로 재구성."""
    amt_cols = ['전기금액', '당기금액', '전기전표수', '당기전표수']
    groups = list(result.groupby(unit_col, sort=True)) if unit_col else [(None, result)]
    pieces = []
    for unit, g in groups:
        g = g.sort_values(['당기금액', '전기금액'], ascending=[False, False])
        top, rest = g.head(top_n).copy(), g.iloc[top_n:]
        top.insert(0, '순위', range(1, len(top) + 1))
        label = f'{unit} ' if unit is not None else ''
        summary = []
        for name, part in ((f'{label}Top{top_n} 소계', top), (f'{label}기타({len(rest)}개사)', rest),
                           (f'{label}합계', g)):
            row = {'순위': '', '거래처명': name}
            if unit_col: row[unit_col] = unit
            for c in amt_cols: row[c] = part[c].sum() if not part.empty else 0
            summary.append(row)
        summ = pd.DataFrame(summary)
        summ['증감금액'] = summ['당기금액'] - summ['전기금액']
        summ['증감비율(%)'] = [(d / p * 100) if p else 0.0
                             for d, p in zip(summ['증감금액'], summ['전기금액'])]
        pieces += [top, summ]

        # 검증: 단위 합계 = 원장 해당 계정(단위) 금액 합계
        src = sub[sub[unit_col] == unit] if unit_col else sub
        for gb, col in (('전기', '전기금액'), ('당기', '당기금액')):
            src_sum = src.loc[src['구분'].astype(str).str.strip() == gb, '_amt'].sum()
            if abs(src_sum - g[col].sum()) > 0.5:
                print(f'  [경고] 거래처비교 {acct} {label}{gb} 합계 불일치: '
                      f'원장 {src_sum:,.0f} vs 결과 {g[col].sum():,.0f}')
    out_df = pd.concat(pieces, ignore_index=True)
    return out_df[['순위'] + [c for c in out_df.columns if c != '순위']]


def analyze_client_comparison(df: pd.DataFrame, params_list: list) -> dict:
    UNIT_COL = '전표관리단위'
    COST_COL = '비용구분'
    # 계정별 방향(금액열 → 구분 순 fallback) + 관리단위/비용구분 분리 여부(선택,
    # samdong 등 원장에 '전표관리단위'(본사/2공장 등)·'비용구분'(판관/제조 등) 컬럼이
    # 있는 회사에서만 파라미터 시트에 같은 이름의 열을 Y로 채워 사용 — 계정마다
    # 개별 지정, 없으면 기존과 동일하게 미적용)
    # 개수(선택, 2026-11-02 blue sky 요청): 숫자를 적은 계정은 (관리단위 Y면 단위별로)
    # 당기금액 상위 N개 거래처만 남기고 'Top N 소계'/'기타'/'합계' 행을 덧붙인다.
    # 합계 행이 곧 계정별(단위별) 전기·당기 총액이라 원장 합계와 검증한다.
    acct_dir, acct_split_unit, acct_split_cost, acct_top_n = {}, {}, {}, {}
    for p in params_list:
        acct = _nv(p.get('계정과목',''))
        if not acct: continue
        n_key = next((k for k in p.keys() if str(k).strip() == '개수'), None)
        n_val = int(_safe_float(p.get(n_key), 0)) if n_key else 0
        if n_val > 0: acct_top_n[acct] = n_val
        vtype = (_nv(p.get('금액열',''), blank_vals=('nan','none',''))
                 or _nv(p.get('구분',''), blank_vals=('nan','none',''))
                 or '차변')
        if vtype not in ('차변','대변','both'): vtype = '차변'
        acct_dir[acct] = vtype
        unit_key = next((k for k in p.keys() if '관리단위' in str(k)), None)
        acct_split_unit[acct] = bool(unit_key) and \
            _nv(str(p.get(unit_key, '')), blank_vals=('nan','none','')).strip().upper() in ('Y', 'O', 'TRUE')
        cost_key = next((k for k in p.keys() if '비용구분' in str(k)), None)
        acct_split_cost[acct] = bool(cost_key) and \
            _nv(str(p.get(cost_key, '')), blank_vals=('nan','none','')).strip().upper() in ('Y', 'O', 'TRUE')
    if not acct_dir: acct_dir = {'접대비': '차변'}

    if COL_ACCOUNT not in df.columns or COL_CLIENT not in df.columns: return {}
    if '구분' not in df.columns: return {}

    df_w = df.copy()
    gc = _get_gubun_col(df_w)
    if gc: df_w[gc] = df_w[gc].astype(str).str.strip()
    has_unit_col = UNIT_COL in df_w.columns
    has_cost_col = COST_COL in df_w.columns

    # 계정별로 개별 방향 적용 + (지정 시) 전표관리단위/비용구분별로 분리 집계
    out = {}
    for acct, vtype in acct_dir.items():
        sub = df_w[_account_match_flexible(df_w[COL_ACCOUNT], acct)].copy()
        if sub.empty: continue
        if vtype == '차변':
            sub['_amt'] = pd.to_numeric(sub[COL_DEBIT], errors='coerce').fillna(0)
        elif vtype == '대변':
            sub['_amt'] = pd.to_numeric(sub[COL_CREDIT], errors='coerce').fillna(0)
        else:
            sub['_amt'] = (pd.to_numeric(sub[COL_DEBIT], errors='coerce').fillna(0)
                          + pd.to_numeric(sub[COL_CREDIT], errors='coerce').fillna(0))

        split_unit = acct_split_unit.get(acct, False) and has_unit_col
        split_cost = acct_split_cost.get(acct, False) and has_cost_col
        index_cols = [COL_ACCOUNT, COL_CLIENT] + ([UNIT_COL] if split_unit else []) \
                     + ([COST_COL] if split_cost else [])
        if split_unit:
            sub[UNIT_COL] = sub[UNIT_COL].astype(str).str.strip()
        if split_cost:
            sub[COST_COL] = sub[COST_COL].astype(str).str.strip()

        pivot = sub.pivot_table(index=index_cols, columns='구분',
                                 values='_amt', aggfunc=['sum','count'], fill_value=0)
        if pivot.empty: continue

        result = pd.DataFrame(index=pivot.index)
        for col in ['전기금액','당기금액','전기전표수','당기전표수']: result[col] = 0
        for (agg_fn, gubun) in pivot.columns:
            g = str(gubun).strip()
            col_key = f'{g}금액' if agg_fn == 'sum' else f'{g}전표수'
            result[col_key] = pivot[(agg_fn, gubun)].reindex(result.index).fillna(0)
        result = result.fillna(0)
        for c in ['전기전표수','당기전표수']:
            if c in result.columns: result[c] = result[c].astype(int)
        result['증감금액'] = result.get('당기금액', 0) - result.get('전기금액', 0)
        result['증감비율(%)'] = result.apply(
            lambda r: (r['증감금액']/r['전기금액']*100) if r.get('전기금액',0) != 0 else 0.0, axis=1)
        sort_cols = ([UNIT_COL] if split_unit else []) + ['_abs', '당기금액']
        sort_asc  = ([True] if split_unit else []) + [False, False]
        result = (result.assign(_abs=result['증감금액'].abs())
                        .sort_values(sort_cols, ascending=sort_asc)
                        .drop(columns=['_abs']).reset_index())
        result = result.rename(columns={COL_ACCOUNT: '계정명', COL_CLIENT: '거래처명'}).drop(columns=['계정명'])

        top_n = acct_top_n.get(acct)
        if top_n:
            result = _client_comparison_top_n(result, sub, top_n, acct,
                                              UNIT_COL if split_unit else None)

        sname = _safe_sheet(re.sub(r"[^가-힣a-zA-Z0-9]","",str(acct))[:20])
        out[sname] = result
    return out


# ── 3. 벤포드 분석 ────────────────────────────────────────────────────────────
_BENFORD_EXPLANATION = (
    '자연 발생 데이터의 첫 자리 수는 1부터 9까지의 숫자가 균등하게 분포하지 않고, '
    '1이 약 30%, 9가 약 4.6%의 확률로 나타난다는 법칙입니다. 실제 분포가 이와 크게 '
    '다를 경우 인위적인 조작이나 이상 징후를 의심할 수 있습니다.'
)

def analyze_benford(df: pd.DataFrame, params_list: list) -> dict:
    targets = []
    for p in params_list:
        acct = _nv(p.get('계정과목',''))
        col  = _nv(p.get('금액열',''), blank_vals=('nan','none','')) or '차변'
        if col not in ('차변','대변'): col = '차변'
        if acct: targets.append((acct, col))
    if not targets: targets = list(DEFAULT_BENFORD_TARGETS)

    out, images = {}, []
    for acct, direction in targets:
        tcol   = COL_DEBIT if direction == '차변' else COL_CREDIT
        mask   = _account_match_flexible(df[COL_ACCOUNT], acct)
        subset = df[mask & (df[tcol] > 0)].copy()
        n      = len(subset)
        _dir_short = '차' if direction == '차변' else '대'
        sheet_key = f'{acct}_{_dir_short}'
        if n < BENFORD_MIN_ROWS:
            out[sheet_key] = pd.DataFrame([{'계정':acct,'방향':direction,'숫자':'-','발생건수':0,
                                            '실제비율(%)':0,'이론비율(%)':0,'차이(%p)':0,
                                            '비고':f'데이터 부족({n}건)'}])
            out.setdefault('_legend_rows', {})[sheet_key] = [(_BENFORD_EXPLANATION, None)]
            continue
        subset['Digit'] = subset[tcol].apply(get_first_digit)
        dg     = subset[subset['Digit'] >= 1]['Digit']
        counts = dg.value_counts(normalize=True).sort_index()
        raw    = dg.value_counts().sort_index()
        img    = draw_benford_chart(acct, direction, counts, BENFORD_PROBS)
        if img: images.append((acct, direction, img))
        rows = []
        for d in range(1, 10):
            actual = counts.get(d, 0.0)
            theory = BENFORD_PROBS[d]
            rows.append({'계정':acct,'방향':direction,'숫자':d,'발생건수':int(raw.get(d,0)),
                         '실제비율(%)':round(actual*100,2),'이론비율(%)':round(theory*100,2),
                         '차이(%p)':round((actual-theory)*100,2),
                         '이상여부':'Y' if abs(actual-theory)>0.05 else ''})
        out[sheet_key] = pd.DataFrame(rows)
        out.setdefault('_legend_rows', {})[sheet_key] = [(_BENFORD_EXPLANATION, None)]

    if images: out['_benford_images'] = images   # 특수 키: save_results에서 차트 삽입
    return out


# ── 당기 계정별원장 기초/기말잔액표 공용 헬퍼 (4번 데이터개요에서 사용) ─────────
_LEDGER_SHEET_PREFIX_RE = re.compile(r'^\d+_')
_LEDGER_SHEET_CODE_RE   = re.compile(r'\(\d+\)\s*$')
_LEDGER_OPEN_KEYWORDS   = ('전기이월', '기초잔액')
_LEDGER_SKIP_KEYWORDS   = ('월계', '누계', '합계')

# 차감계정 라벨 세분화 (계산식은 손대지 않고 '구분' 표시만 정교화).
# - 자산차감 키워드: 대변성격으로 감지되면 자산차감(예: 감가상각누계액·대손충당금은
#   실제로 대변성격이며 자산을 순액으로 줄이는 역할)
# - 부채차감 키워드: 차변성격으로 감지되면 부채차감(예: 사채할인발행차금, 퇴직급여충당금/
#   퇴직급여충당부채를 상계하는 사외적립자산·퇴직연금운용자산 — 2026-08-12 사용자 확인)
# - 애매(양쪽 다 나올 수 있는 계정): 감지된 방향에 따라 자산차감/부채차감을 자동 판정
#   (예: 현재가치할인차금은 대상이 채권이면 자산차감, 채무면 부채차감)
# 주의: '충당금'이 들어간다고 전부 차감계정은 아님 — 퇴직급여충당금(퇴직급여충당부채)은
# 그 자체가 부채 계정이라 목록에서 제외함 (2026-08-12 사용자 확인).
_LEDGER_CONTRA_ASSET_KEYWORDS = ('감가상각누계액', '대손충당금', '재고평가충당금',
                                  '재고자산평가충당금', '손상차손누계액')
_LEDGER_CONTRA_LIAB_KEYWORDS  = ('사채할인발행차금', '퇴직연금운영자산', '퇴직연금운용자산',
                                  '사외적립자산')
_LEDGER_CONTRA_AMBIGUOUS_KEYWORDS = ('현재가치할인차금',)

def _refine_ledger_gubun(acct_name: str, gubun: str) -> str:
    """'자산/비용'·'부채/자본/수익' 라벨을 차감계정이면 '자산차감'·'부채차감'으로 세분화."""
    if gubun not in ('자산/비용', '부채/자본/수익'):
        return gubun
    if any(k in acct_name for k in _LEDGER_CONTRA_ASSET_KEYWORDS):
        return '자산차감'
    if any(k in acct_name for k in _LEDGER_CONTRA_LIAB_KEYWORDS):
        return '부채차감'
    if any(k in acct_name for k in _LEDGER_CONTRA_AMBIGUOUS_KEYWORDS):
        return '자산차감' if gubun == '부채/자본/수익' else '부채차감'
    return gubun

# TB_TO_GL_TEST 시트를 재무상태표·손익계산서 순서(자산→부채→자본→수익→비용)로 정렬하기
# 위한 분류 (2026-10-22 blue sky 요청). 원장 '구분'은 자산/비용·부채/자본/수익까지만 갈리고
# 원장 나열 순서도 회사마다 달라(sejoong은 부채부터) 계정명 키워드 + 기초잔액으로 보강한다.
# 손익계정은 당기 원장 기초잔액이 0이므로, 기초잔액이 있으면 재무상태표 계정으로 본다.
_TB_CATEGORY_ORDER = ('자산', '부채', '자본', '수익', '비용', '기타')
_TB_CAPITAL_RE = re.compile(r'자본금|잉여금|결손금|주식발행초과금|자기주식|자본조정|기타포괄|'
                            r'적립금|준비금|합병차익|주식매수선택권')
_TB_BS_HINT_RE = re.compile(r'^(장기)?(선급|미지급|미수|선수|예수|선납|가지급|가수|부가)|'
                            r'충당금(?!전입)|누계액|매출금|매출채권|매입금|매입채무|'
                            r'자산$|자산\(|부채$|부채\(|보증금|대급금|수탁금')
_TB_REVENUE_RE = re.compile(r'매출(?!원가)|수익|이익|차익|수입|판매|환입')
_TB_EXPENSE_RE = re.compile(r'원가|비용|손실|차손|상각|비$|비[(_-]|급여|급료|임금|상여|수당|잡급|'
                            r'보수|세금과공과|법인세|소득세등|수수료|이자|기부금|보험료|임차료|전입액')
_TB_CONTRA_ASSET_RE = re.compile(r'대손충당금|평가충당금|누계액|\(국\)')   # (국)=국고보조금 차감
_TB_LIAB_RE = re.compile(r'차입금|차월|사채|미지급|선수|예수|부채|충당금|가수금|수탁금|매입금|'
                         r'매입채무|유동성장기|상환할증금|우선주|임대보증금')
_TB_ASSET_RE = re.compile(r'현금|예금|적금|신탁|증권|CMA|DLB|ELB|RP|어음|매출금|채권|미수|선급|'
                          r'선납|대여금|보증금|가지급|대급금|전도금|입체금|재고|상품|제품|재료|'
                          r'재공품|저장품|미착품|토지|건물|구축물|기계|차량|비품|공구|시설|건설중|'
                          r'권$|권\(|자산|투자|출자금|통화선도|서화|전환금|예치금')


def _tb_category(name: str, gubun: str, opening: float) -> str:
    """계정명·원장 구분·기초잔액으로 자산/부채/자본/수익/비용(못 정하면 기타) 판정."""
    n = re.sub(r'\s', '', str(name))
    if gubun == '자산차감':
        return '자산'
    if gubun == '부채차감':
        return '부채'
    if _TB_CAPITAL_RE.search(n):
        return '자본'
    if not opening and not _TB_BS_HINT_RE.search(n):
        if _TB_REVENUE_RE.search(n):
            return '수익'
        if _TB_EXPENSE_RE.search(n):
            return '비용'
    if _TB_CONTRA_ASSET_RE.search(n):
        return '자산'
    if gubun == '자산/비용':
        return '자산'
    if gubun == '부채/자본/수익':
        return '부채'
    if _TB_LIAB_RE.search(n):
        return '부채'
    if _TB_ASSET_RE.search(n):
        return '자산'
    return '기타'


def _find_current_ledger_files(current_dir: str) -> list:
    """
    data/current 폴더에서 파일명에 '계정별원장'이 들어간 당기 파일 경로를 모두 탐색.
    sejoong처럼 자산/부채/수익비용이 파일 단위로 나뉜 회사는 여러 개가 나올 수 있다.
    """
    if not os.path.isdir(current_dir):
        return []
    names = sorted(os.listdir(current_dir))
    # 회사 preprocess가 원본 .xlsx를 '{원본명}_변환.xlsx'로 바꿔둔 경우(예: kyungnam) 원본은
    # 엔진이 못 읽는 형식이므로 제외하고 변환본만 쓴다. 변환본이 없으면 종전과 동일.
    return [os.path.join(current_dir, f) for f in names
            if '계정별원장' in f and f.endswith('.xlsx') and not f.startswith('~$')
            and f[:-5] + '_변환.xlsx' not in names]

def _clean_ledger_account_name(sheet_name: str) -> str:
    """시트명 '0_당좌예금(10200)' -> '당좌예금' (순번 접두어 + 계정코드 접미어 제거)."""
    name = _LEDGER_SHEET_PREFIX_RE.sub('', str(sheet_name))
    name = _LEDGER_SHEET_CODE_RE.sub('', name).strip()
    return name

def _acct_match_key(name) -> str:
    """계정명 매칭용 정규화 키. 엑셀 시트명은 '/'를 못 쓰기 때문에 원장 파일에서
    'A/S매출' 같은 계정이 'A S매출'(슬래시→공백)로 저장되는 경우가 있어, 분개장
    계정명과 원장 계정명을 대사할 때 공백·슬래시 차이를 무시하고 비교한다."""
    return re.sub(r'[\s/]', '', str(name))

def _clean_ledger_text(s) -> str:
    """적요란 텍스트에서 공백·대괄호 제거 (예: '[ 전 기 이 월 ]' -> '전기이월')."""
    if s is None:
        return ''
    return re.sub(r'[\s\[\]]', '', str(s))

def _compute_ledger_balance(records: list) -> dict:
    """
    ERP 형식과 무관한 공용 계산부. records는 계정 1개 분량의 거래를 시간순으로 나열한
    (종류, 차변, 대변, 잔액) 튜플 리스트 — 종류는 'open'(기초잔액 행) 또는 'txn'(실거래 행)만
    포함하고, 월계/누계/소계 같은 집계 행은 호출부(형식별 추출 함수)에서 이미 제외한 상태여야 한다.

    기초잔액·차변합계·대변합계·원장상 최종 표시잔액을 구한다.
    구분(자산/비용 vs 부채/자본/수익) 판정: 마지막 행 하나만 보면 그 행의 잔액이
    비어 있는 특수 케이스(예: 기말 결산정리 행이 잔액을 갱신하지 않고 남겨두는 경우)에
    취약하므로, 기초잔액 이후 각 거래 행마다 누적(차변-대변)을 계속 추적하면서
    잔액이 채워진 모든 행에 대해 '자산/비용 부호'와 '부채/자본/수익 부호' 중 어느 쪽과
    일치하는지 투표(voting)하여 다수결로 구분을 정한다. records가 비어 있으면 None.
    """
    if not records:
        return None

    open_debit = open_credit = 0.0
    sum_debit  = sum_credit  = 0.0
    last_balance = 0.0
    running_signed = 0.0        # 누적(차변-대변) — 자산/비용 부호 기준
    votes_asset = votes_liab = 0

    for typ, debit, credit, balance in records:
        if typ == 'open':
            open_debit, open_credit = debit, credit
            running_signed = open_debit - open_credit
        else:
            sum_debit  += debit
            sum_credit += credit
            running_signed += debit - credit

        if balance is not None:
            try:
                actual = float(balance)
                last_balance = actual
                TOL = 1
                asset_match = abs(running_signed - actual) <= TOL
                liab_match  = abs(-running_signed - actual) <= TOL
                # 잔액이 정확히 0인 행은 자산식·부채식이 둘 다 들어맞아(0=0) 구분에
                # 정보를 주지 못한다. 예전엔 if/elif 순서 때문에 이런 동률이 항상
                # 자산 쪽에 표를 던져, 부채 계정도 당기 중 잔액이 0으로 떨어지면
                # 자산/비용으로 잘못 판정되곤 했다(예: 보증예수금 전액 반환 케이스).
                # 정확히 한쪽만 들어맞을 때만 표를 던지고, 둘 다 맞으면 기권한다.
                if asset_match and not liab_match:
                    votes_asset += 1
                elif liab_match and not asset_match:
                    votes_liab += 1
            except (TypeError, ValueError):
                pass

    # 원장 마지막 행의 잔액 칸이 비어 있으면(더존류 ERP가 잔액이 정확히 0일 때
    # 숫자 0 대신 공백으로 표시하는 관행) 그 앞 행의 잔액을 그대로 끌어오지 않고
    # 0으로 처리한다. 마지막 행 자체에 값이 있으면 위 루프에서 이미 반영됨.
    last_raw = records[-1][3]
    if last_raw is None or (isinstance(last_raw, str) and not last_raw.strip()):
        last_balance = 0.0

    calc_asset = running_signed          # 자산/비용: 기초+차변-대변 누적
    calc_liab  = -running_signed         # 부채/자본/수익: 기초-차변+대변 누적

    if open_debit == 0 and open_credit == 0 and sum_debit == 0 and sum_credit == 0:
        gubun, calc = '데이터없음', 0.0        # 기초잔액도 당기 거래도 없는 휴면 계정
    elif votes_asset == 0 and votes_liab == 0:
        gubun, calc = '검증필요', calc_asset
    elif votes_asset >= votes_liab:
        gubun, calc = '자산/비용', calc_asset
    else:
        gubun, calc = '부채/자본/수익', calc_liab

    return {
        '기초잔액':      open_debit if open_debit else (open_credit if open_credit else 0.0),
        '차변합계':      sum_debit,
        '대변합계':      sum_credit,
        '구분':          gubun,
        '기말잔액(계산)': calc,
        '최종표시잔액(원장)': last_balance,
        '차이':          round(calc - last_balance, 2),
    }

def _extract_duzon_style_records(ws) -> list:
    """
    더존 계열(예: graphy, dae_il) 시트 1개(열: 날짜/적요란/코드/거래처명/사업자등록번호/
    차변/대변/잔액)에서 (종류, 차변, 대변, 잔액) 레코드 리스트를 뽑는다.
    """
    # 사업자등록번호 열이 없는 7열 더존 양식(날짜/적요란/코드/거래처/차변/대변/잔액,
    # 예: samdong_material, 2026-11-04)은 머리글로 판별해 차변·대변·잔액 위치를 한 칸 당긴다.
    # 그 외(기존 8열 양식)는 종전 위치 그대로 — 타사 결과 불변.
    header = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ()) or ()
    hdr = [str(h).strip() if h is not None else '' for h in header]
    if hdr[:7] == ['날짜', '적요란', '코드', '거래처', '차변', '대변', '잔액']:
        min_len, i_dr, i_cr, i_bal = 7, 4, 5, 6
    else:
        min_len, i_dr, i_cr, i_bal = 8, 5, 6, 7

    records = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row is None or len(row) < min_len:
            continue
        desc, debit, credit, balance = row[1], row[i_dr] or 0, row[i_cr] or 0, row[i_bal]
        debit, credit = float(debit) if debit else 0.0, float(credit) if credit else 0.0
        text = _clean_ledger_text(desc)
        if not text and not debit and not credit and balance is None:
            continue
        if any(k in text for k in _LEDGER_OPEN_KEYWORDS):
            records.append(('open', debit, credit, balance))
        elif text in _LEDGER_SKIP_KEYWORDS:
            continue
        else:
            records.append(('txn', debit, credit, balance))
    return records

# sejoong 계열: 파일 1개 = 대분류(자산/부채/수익비용 등) 1개, 시트 1개에 여러 계정이
# '전월이월' 행으로 구분되어 연속 나열됨 (2026-08-12 확인).
# 컬럼(0-idx): 0 계정과목 / 1 계정과목명 / 4 일자 / 5 전표번호 / 9 차변금액 / 10 대변금액 / 11 잔액
_SEJOONG_STYLE_OPEN_LABELS = ('전월이월', '전기이월', '기초잔액')
_SEJOONG_STYLE_SKIP_LABELS = ('계정별월별소계', '계정별누계', '총누계', '총계', '합계')

def _iter_sejoong_style_ledger_accounts(ws):
    """
    sejoong 계열 시트에서 계정별로 (계정명, records) 를 순서대로 만들어 낸다.
    파일이 대용량이라 원본 파일 내에 헤더 행이 중간에 재삽입된 경우(계정과목=='계정과목')도
    있어 이를 건너뛴다.
    """
    current_name = None
    current_records = []

    for row in ws.iter_rows(min_row=2, values_only=True):
        if row is None or len(row) < 12:
            continue
        code, name, jeonpyo = row[0], row[1], row[5]
        if code == '계정과목':                  # 재삽입된 헤더 행
            continue
        jeonpyo_norm = _clean_ledger_text(jeonpyo)
        debit  = float(row[9])  if row[9]  else 0.0
        credit = float(row[10]) if row[10] else 0.0
        balance = row[11]

        if jeonpyo_norm in _SEJOONG_STYLE_OPEN_LABELS:
            if current_name is not None:
                yield current_name, current_records
            current_name = str(name).strip() if name else ''
            current_records = [('open', debit, credit, balance)]
            continue

        if code is None:
            continue                             # 소계/누계/총계 행 또는 빈 행 — 실거래 아님

        if current_name is None:
            continue                             # 전월이월 행을 만나기 전의 고아 행 방어

        current_records.append(('txn', debit, credit, balance))

    if current_name is not None:
        yield current_name, current_records

# daesun 계열: 시트 1개에 '계정명'/'회계일자' 헤더로 여러 계정이 행 단위로 나열됨
# (2026-10-22 확인). 계정 구분은 0열 계정명 값이 바뀌는 지점, 기초잔액 행은
# 회계일자 칸이 '전일이월', 집계 행은 '월계'/'누계'. 기초잔액이 없는 계정은
# '전일이월' 행 없이 바로 거래 행부터 시작한다.
# 컬럼(0-idx): 0 계정명 / 1 회계일자 / 5 차변 / 6 대변 / 7 잔액
_DAESUN_STYLE_OPEN_LABELS = ('전일이월', '전기이월', '기초잔액')

def _iter_daesun_style_ledger_accounts(ws):
    """daesun 계열 시트에서 계정별로 (계정명, records) 를 순서대로 만들어 낸다."""
    current_name = None
    current_records = []

    for row in ws.iter_rows(min_row=2, values_only=True):
        if row is None or len(row) < 8:
            continue
        name = str(row[0]).strip() if row[0] is not None else ''
        if not name or name == '계정명':        # 빈 행 또는 재삽입된 헤더 행
            continue
        if name != current_name:
            if current_name is not None:
                yield current_name, current_records
            current_name, current_records = name, []

        label = _clean_ledger_text(row[1])
        if label in _LEDGER_SKIP_KEYWORDS:
            continue
        debit  = float(row[5]) if row[5] else 0.0
        credit = float(row[6]) if row[6] else 0.0
        kind = 'open' if label in _DAESUN_STYLE_OPEN_LABELS else 'txn'
        current_records.append((kind, debit, credit, row[7]))

    if current_name is not None:
        yield current_name, current_records

# brantree 계열: 시트 1개에 '계정코드'/'계정명' 헤더로 여러 계정이 행 단위로 나열됨
# (2026-12-22 확인). 열: 계정코드/계정명/날짜/적요란/코드/거래처명/사업자번호/차변/대변/잔액.
# 계정 구분은 계정코드 값이 바뀌는 지점, 기초잔액 행은 적요란 '[ 전 기 이 월 ]'.
# 잔액은 일자 마지막 행에만 표시된다. 같은 계정명이 여러 코드에 쓰이므로
# (대손충당금 10900/12100/13200 등) 계정명은 분개장과 같은 '[코드]계정명' 형식으로 낸다.
def _iter_brantree_style_ledger_accounts(ws, header):
    """brantree 계열 시트에서 계정별로 ('[코드]계정명', records) 를 순서대로 만들어 낸다."""
    hdr = [str(h).strip() if h is not None else '' for h in header]
    i_code, i_name, i_desc = hdr.index('계정코드'), hdr.index('계정명'), hdr.index('적요란')
    i_dr, i_cr, i_bal = hdr.index('차변'), hdr.index('대변'), hdr.index('잔액')
    need = max(i_code, i_name, i_desc, i_dr, i_cr, i_bal) + 1
    current_code, current_name, current_records = None, None, []

    for row in ws.iter_rows(min_row=2, values_only=True):
        if row is None or len(row) < need:
            continue
        code = str(row[i_code]).strip() if row[i_code] is not None else ''
        if not code or code == '계정코드':      # 빈 행 또는 재삽입된 헤더 행
            continue
        if code != current_code:
            if current_name is not None:
                yield current_name, current_records
            name = str(row[i_name]).strip() if row[i_name] is not None else ''
            current_code, current_name, current_records = code, f'[{code}]{name}', []

        text = _clean_ledger_text(row[i_desc])
        if text in _LEDGER_SKIP_KEYWORDS:
            continue
        debit  = float(row[i_dr]) if row[i_dr] else 0.0
        credit = float(row[i_cr]) if row[i_cr] else 0.0
        kind = 'open' if any(k in text for k in _LEDGER_OPEN_KEYWORDS) else 'txn'
        current_records.append((kind, debit, credit, row[i_bal]))

    if current_name is not None:
        yield current_name, current_records

def _build_ledger_balance_table(ledger_path: str) -> pd.DataFrame:
    """
    계정별원장 파일 1개를 읽어 계정별 기초/기말잔액표를 만든다. 네 형식을 자동 감지한다:
      - brantree 계열: 시트 1개에 '계정코드'/'계정명' 헤더로 여러 계정이 나열됨
      - 더존 계열: 시트 1개 = 계정 1개, 시트명 '0_계정명(코드)'
      - sejoong 계열: 시트 1개에 '계정과목'/'계정과목명' 헤더로 여러 계정이 나열됨
      - daesun 계열: 시트 1개에 '계정명'/'회계일자' 헤더로 여러 계정이 나열됨
    """
    wb = openpyxl.load_workbook(ledger_path, read_only=True, data_only=True)
    try:
        first_ws = wb[wb.sheetnames[0]]
        header = next(first_ws.iter_rows(min_row=1, max_row=1, values_only=True), ())
        is_sejoong_style = (len(wb.sheetnames) == 1 and len(header) >= 2
                             and header[0] == '계정과목' and header[1] == '계정과목명')
        is_daesun_style = (len(wb.sheetnames) == 1 and len(header) >= 2
                           and header[0] == '계정명' and header[1] == '회계일자')
        is_brantree_style = (len(wb.sheetnames) == 1 and len(header) >= 2
                             and header[0] == '계정코드' and header[1] == '계정명')

        rows = []
        if is_brantree_style:
            print(f'  [계정별원장] brantree 계열 형식(단일 시트·계정코드/계정명) 감지: '
                  f'{os.path.basename(ledger_path)}')
            for acct_name, records in _iter_brantree_style_ledger_accounts(first_ws, header):
                result = _compute_ledger_balance(records)
                if result is None:
                    continue
                result['구분'] = _refine_ledger_gubun(acct_name, result['구분'])
                rows.append({'계정명': acct_name, **result})
        elif is_daesun_style:
            print(f'  [계정별원장] daesun 계열 형식(단일 시트·계정명/회계일자) 감지: '
                  f'{os.path.basename(ledger_path)}')
            for acct_name, records in _iter_daesun_style_ledger_accounts(first_ws):
                result = _compute_ledger_balance(records)
                if result is None:
                    continue
                result['구분'] = _refine_ledger_gubun(acct_name, result['구분'])
                rows.append({'계정명': acct_name, **result})
        elif is_sejoong_style:
            print(f'  [계정별원장] sejoong 계열 형식(단일 시트·전월이월 구분) 감지: '
                  f'{os.path.basename(ledger_path)}')
            for acct_name, records in _iter_sejoong_style_ledger_accounts(first_ws):
                result = _compute_ledger_balance(records)
                if result is None:
                    continue
                result['구분'] = _refine_ledger_gubun(acct_name, result['구분'])
                rows.append({'계정명': acct_name, **result})
        else:
            for sn in wb.sheetnames:
                result = _compute_ledger_balance(_extract_duzon_style_records(wb[sn]))
                if result is None:
                    continue
                acct_name = _clean_ledger_account_name(sn)
                result['구분'] = _refine_ledger_gubun(acct_name, result['구분'])
                rows.append({'계정명': acct_name, **result})
    finally:
        wb.close()
    return pd.DataFrame(rows) if rows else pd.DataFrame()


# ── 4. 데이터 개요 ────────────────────────────────────────────────────────────
def analyze_data_overview(df: pd.DataFrame, params_list: list) -> dict:
    """4. 데이터 개요 — 분석대상(구분)에 따라 기간별로 따로 만든다.
    당기: 기존 시트명 그대로(data/current 계정별원장과 대사).
    전기: 시트명 앞에 '전기_'(data/previous 전기 계정별원장과 대사).
    전체: 당기 시트 + 전기 시트를 따로 출력 — 당기·전기 전표를 합산하면 당기 원장과
    대사하는 TB_TO_GL_TEST가 틀어지므로 절대 합치지 않는다(2026-11-06 blue sky 요청).
    전기 시트명은 mapping_list가 부분일치로 찾는 당기 시트명('계정별_기말잔액(TB_TO_GL_TEST)'
    등)을 포함하지 않도록 '전기_기말잔액(TB_TO_GL_TEST)'처럼 짓고, 당기 시트 뒤에 둔다."""
    periods = (set(df['구분'].dropna().astype(str)) if '구분' in df.columns else set())
    if '전기' not in periods:
        return _data_overview_one(df, '당기')
    out = {}
    if '당기' in periods:
        out.update(_data_overview_one(df[df['구분'] == '당기'], '당기'))
    prev = _data_overview_one(df[df['구분'] == '전기'], '전기')
    rename = {k: ('전기_기말잔액(TB_TO_GL_TEST)' if k == '계정별_기말잔액(TB_TO_GL_TEST)'
                  else f'전기_{k}') for k in prev if not k.startswith('_')}
    for k, v in prev.items():
        if k.startswith('_'):
            if isinstance(v, dict):
                out.setdefault(k, {}).update({rename.get(sk, sk): sv for sk, sv in v.items()})
            continue
        out[rename[k]] = v
    return out


def _data_overview_one(df: pd.DataFrame, period: str) -> dict:
    """한 기간(당기/전기) 분의 데이터 개요. 계정별원장은 당기=data/current,
    전기=data/previous에서 읽는다."""
    ledger_sub = 'current' if period == '당기' else 'previous'
    summary = pd.DataFrame({
        '항목': ['총 행수','총 차변','총 대변','계정 수','시작일','종료일'],
        '값': [len(df),
               df[COL_DEBIT].sum()  if COL_DEBIT   in df.columns else 0,
               df[COL_CREDIT].sum() if COL_CREDIT  in df.columns else 0,
               df[COL_ACCOUNT].nunique() if COL_ACCOUNT in df.columns else 0,
               df[COL_DATE].min() if COL_DATE in df.columns else '-',
               df[COL_DATE].max() if COL_DATE in df.columns else '-']
    })
    if COL_ACCOUNT in df.columns and COL_DEBIT in df.columns and COL_CREDIT in df.columns:
        d = df[df[COL_DEBIT]!=0].groupby(COL_ACCOUNT)[COL_DEBIT].agg(['count','sum','mean','std'])
        d.columns = ['전표건수(차)','차변합계','평균금액(차)','표준편차(차)']
        c = df[df[COL_CREDIT]!=0].groupby(COL_ACCOUNT)[COL_CREDIT].agg(['count','sum','mean','std'])
        c.columns = ['전표건수(대)','대변합계','평균금액(대)','표준편차(대)']
        stats = pd.concat([d, c], axis=1).fillna(0).sort_values('차변합계',ascending=False).reset_index()
    else:
        stats = pd.DataFrame()

    out = {'요약': summary, '계정별': stats}

    # 계정별(비용구분): samdong 등 원장에 '비용구분'(판관/제조) 컬럼이 있는 회사 전용.
    # 같은 계정명이 제조·판관에 함께 쓰이는 경우를 보도록 계정×비용구분 합계를 별도 시트로
    # 낸다. '계정별' 시트와 TB_TO_GL_TEST는 계정별원장 대사용이라 계정 합계 그대로 둔다
    # (2026-11-05 blue sky 요청).
    if '비용구분' in df.columns and not stats.empty:
        cv = df['비용구분'].fillna('').astype(str).str.strip()
        sub = df[cv != ''].assign(비용구분=cv[cv != ''])
        if not sub.empty:
            g = sub.groupby([COL_ACCOUNT, '비용구분'])
            split = pd.DataFrame({
                '전표건수(차)': g[COL_DEBIT].apply(lambda s: int((s != 0).sum())),
                '차변합계': g[COL_DEBIT].sum(),
                '전표건수(대)': g[COL_CREDIT].apply(lambda s: int((s != 0).sum())),
                '대변합계': g[COL_CREDIT].sum(),
            }).reset_index()
            n_cost = split.groupby(COL_ACCOUNT)['비용구분'].transform('nunique')
            split.insert(2, '혼재여부', np.where(n_cost > 1, '제조·판관 혼재', ''))
            acct_pos = {a: i for i, a in enumerate(stats[COL_ACCOUNT])}
            cost_order = {'판관': 0, '제조': 1}
            split['_a'] = split[COL_ACCOUNT].map(acct_pos).fillna(10**9)
            split['_c'] = split['비용구분'].map(cost_order).fillna(2)
            split = split.sort_values(['_a', '_c']).drop(columns=['_a', '_c']).reset_index(drop=True)
            out['계정별(비용구분)'] = split

    if _COMPANY_DIR:
        ledger_paths = _find_current_ledger_files(os.path.join(_COMPANY_DIR, 'data', ledger_sub))
        ledger_tables = []
        for path in ledger_paths:
            t = _build_ledger_balance_table(path)
            if not t.empty:
                t.insert(0, '출처파일', os.path.basename(path))
                ledger_tables.append(t)
        if ledger_tables:
            ledger_all = pd.concat(ledger_tables, axis=0, ignore_index=True)
            out['계정별원장_잔액표'] = ledger_all

            if not stats.empty:
                # 계정별 기말잔액(TB_TO_GL_TEST): 기초잔액·원장기말잔액은 계정별원장,
                # 차변합계·대변합계는 분개장(당기 전표)에서 가져와 재계산 — 계정별원장_잔액표의
                # '기말잔액(계산)'(원장 자체 차대변 기준)과는 출처가 다르다. 재계산한
                # 기말잔액(분개장기준)과 원장의 실제 기말잔액을 대사(차이)해서 수기 검증 없이
                # 바로 불일치 계정을 걸러낼 수 있게 한다.
                def _pick_gubun(s: pd.Series) -> str:
                    # sejoong 계열처럼 계정 하나가 사업부/블록별로 원장에 여러 번 나열되는
                    # 경우, 해당 블록에 그 계정 활동이 없으면 '전월이월' 0행 하나짜리
                    # 유령 블록(구분='데이터없음')이 생긴다. 다수결(mode)에서 이 유령
                    # 블록이 실제 데이터를 가진 블록과 동률·역전되지 않도록, 실제 값이
                    # 하나라도 있으면 '데이터없음'은 후보에서 제외하고 다수결을 낸다.
                    real = s[s != '데이터없음']
                    pool = real if not real.empty else s
                    m = pool.mode()
                    return m.iat[0] if not m.empty else '검증필요'

                ledger_open = ledger_all.groupby('계정명').agg(
                    기초잔액=('기초잔액', 'sum'),
                    기말잔액_원장=('최종표시잔액(원장)', 'sum'),
                    구분=('구분', _pick_gubun),
                ).reset_index().rename(columns={'기말잔액_원장': '기말잔액(원장)'})

                # 계정명 매칭: 엑셀 시트명 제약으로 원장의 'A/S매출'이 'A S매출'처럼
                # 저장돼 분개장 계정명과 글자가 달라지는 경우가 있어, 정규화 키로 대사한다.
                stats_j = stats[['계정명', '차변합계', '대변합계']].copy()
                # 회사 preprocess가 '상위계정명' 열을 둔 경우(ds-eco: 분개장은 세목, 원장은
                # 상위계정 단위 — 2026-12-07 blue sky 요청) TB 대사만 상위계정으로 합산한다.
                # 다른 분석·'계정별' 시트는 세목 그대로. 열이 없는 회사는 종전과 동일.
                if COL_TB_PARENT in df.columns:
                    _pn = df[COL_TB_PARENT].fillna('').astype(str).str.strip()
                    _pn = _pn.where(_pn != '', df[COL_ACCOUNT].astype(str))
                    stats_j = (df.assign(_tb_acct=_pn)
                               .groupby('_tb_acct')[[COL_DEBIT, COL_CREDIT]].sum()
                               .reset_index()
                               .rename(columns={'_tb_acct': '계정명', COL_DEBIT: '차변합계',
                                                COL_CREDIT: '대변합계'}))
                stats_j['_key'] = stats_j['계정명'].map(_acct_match_key)
                ledger_open['_key'] = ledger_open['계정명'].map(_acct_match_key)

                atest = pd.merge(stats_j, ledger_open, on='_key', how='outer',
                                  suffixes=('_분개장', '_원장'))
                atest['계정명'] = atest['계정명_분개장'].fillna(atest['계정명_원장'])
                atest = atest.drop(columns=['계정명_분개장', '계정명_원장', '_key'])
                for col in ('차변합계', '대변합계', '기초잔액', '기말잔액(원장)'):
                    atest[col] = atest[col].fillna(0.0)
                atest['구분'] = atest['구분'].fillna('원장매칭안됨')

                # 대변 증가(신용 잔액) 성격: 부채/자본/수익뿐 아니라 자산차감 계정
                # (예: 감가상각누계액)도 대변에서 늘어나므로 같은 계산식을 쓴다.
                _CREDIT_INCREASE_GUBUN = ('부채/자본/수익', '자산차감')

                def _calc_ending(row):
                    if row['구분'] in _CREDIT_INCREASE_GUBUN:
                        return row['기초잔액'] - row['차변합계'] + row['대변합계']
                    return row['기초잔액'] + row['차변합계'] - row['대변합계']

                atest['기말잔액(분개장기준)'] = atest.apply(_calc_ending, axis=1)
                atest['차이'] = (atest['기말잔액(분개장기준)'] - atest['기말잔액(원장)']).round(2)
                # 자산→부채→자본→수익→비용 순, 같은 분류 안에서는 계정별원장 나열 순서
                # (대개 계정코드순), 원장에 없는 계정은 그 분류 맨 뒤에 계정명순
                atest['분류'] = [_tb_category(n, g, o) for n, g, o in
                                 zip(atest['계정명'], atest['구분'], atest['기초잔액'])]
                ledger_pos = {}
                for i, n in enumerate(ledger_all['계정명'].map(_acct_match_key)):
                    ledger_pos.setdefault(n, i)
                atest['_cat'] = atest['분류'].map(_TB_CATEGORY_ORDER.index)
                atest['_pos'] = atest['계정명'].map(_acct_match_key).map(ledger_pos).fillna(10**9)
                atest = (atest.sort_values(['_cat', '_pos', '계정명'])
                         .drop(columns=['_cat', '_pos']).reset_index(drop=True))

                field_notes = {
                    '기초잔액':
                        f"출처: {period} 계정별원장(data/{ledger_sub} 원장 파일) — 각 계정 시트의 "
                        "'전기이월'/'기초잔액' 행 차변·대변에서 추출.",
                    '차변합계':
                        f"출처: 분개장({period} 전표) — 같은 기간 '계정별' 시트와 동일한 합계"
                        "(계정별원장이 아님).",
                    '대변합계':
                        f"출처: 분개장({period} 전표) — 같은 기간 '계정별' 시트와 동일한 합계"
                        "(계정별원장이 아님).",
                    '기말잔액(분개장기준)':
                        "계산식(구분에 따라 자동 선택): 자산/비용 = 기초잔액+차변합계-대변합계 / "
                        "부채/자본/수익 = 기초잔액-차변합계+대변합계. 원장 자체 차대변으로 계산한 "
                        "'계정별원장_잔액표'의 '기말잔액(계산)'과는 별개 값임.",
                    '기말잔액(원장)':
                        "출처: 계정별원장 — 각 계정 시트 마지막 거래행의 표시잔액(여러 원장 "
                        "파일에 계정이 걸쳐 있으면 합산). 마지막 행 잔액 칸이 비어 있으면 0으로 "
                        "처리(더존류 ERP가 잔액이 정확히 0일 때 공백으로 표시하는 관행).",
                    '차이':
                        "기말잔액(분개장기준) - 기말잔액(원장). 0이 아니면 분개장 합계와 원장 "
                        "표시잔액이 불일치 — 전기말수정분개·원장 갱신 누락·계정명 매칭 실패 등 "
                        "원인 확인 필요.",
                    '구분':
                        f"{period} 계정별원장의 거래·기초잔액 부호로 자동 판정한 계정 성격.",
                    '분류':
                        "자산/부채/자본/수익/비용 — 계정명 키워드·구분·기초잔액으로 자동 판정"
                        "(정렬용, 판정 못 하면 기타). 같은 분류 안은 계정별원장 나열 순서.",
                }
                gubun_value_notes = {
                    '자산/비용':      '차변 증가 계정 — 기말잔액 = 기초잔액+차변합계-대변합계',
                    '부채/자본/수익': '대변 증가 계정 — 기말잔액 = 기초잔액-차변합계+대변합계',
                    '자산차감':       '차감적 평가계정(예: 감가상각누계액) — 자산이지만 대변에서 '
                                      '늘어나 부채/자본/수익과 같은 식 적용: '
                                      '기말잔액 = 기초잔액-차변합계+대변합계',
                    '부채차감':       '차감적 평가계정(예: 사채할인발행차금) — 부채이지만 차변에서 '
                                      '늘어나 자산/비용과 같은 식 적용: '
                                      '기말잔액 = 기초잔액+차변합계-대변합계',
                    '검증필요':       '원장상 잔액이 자산형·부채형 계산식 어느 쪽과도 맞지 않아 '
                                      '자동판정 실패(원장 데이터 확인 필요).',
                    '데이터없음':     f'{period} 계정별원장에 기초잔액도 {period} 거래도 없는 휴면 계정.',
                    '원장매칭안됨':   '분개장에는 있으나 계정별원장에서 동일 계정명을 찾지 못해 '
                                      '매칭 실패(기초잔액·기말잔액(원장) 0으로 처리됨).',
                }

                sheet_name = '계정별_기말잔액(TB_TO_GL_TEST)'
                out[sheet_name] = atest[
                    ['분류', '계정명', '구분', '기초잔액', '차변합계', '대변합계',
                     '기말잔액(분개장기준)', '기말잔액(원장)', '차이']]
                out.setdefault('_column_notes', {})[sheet_name] = field_notes
                out.setdefault('_legend_rows', {})[sheet_name] = (
                    [(k, field_notes[k]) for k in
                     ('기초잔액', '차변합계', '대변합계', '기말잔액(분개장기준)',
                      '기말잔액(원장)', '차이', '구분', '분류')]
                    + [(f'구분={v}', d) for v, d in gubun_value_notes.items()]
                )

    return out


# ── 5. 계정명 리스트 ──────────────────────────────────────────────────────────
def analyze_account_list(df: pd.DataFrame, params_list: list) -> dict:
    if COL_ACCOUNT not in df.columns:
        return {'오류': pd.DataFrame({'오류':['계정명 컬럼 없음']})}
    accs   = sorted({str(a).strip() for a in df[COL_ACCOUNT].dropna() if str(a).strip()})
    simple = pd.DataFrame({'계정명': accs})
    jkey_acc = COL_JOURNAL_KEY if COL_JOURNAL_KEY in df.columns else COL_JOURNAL_ID
    agg_map = {COL_DEBIT:['sum','count'], COL_CREDIT:['sum','count']}
    if jkey_acc in df.columns: agg_map[jkey_acc] = 'nunique'
    stats = df.groupby(COL_ACCOUNT).agg(agg_map).reset_index()
    base_cols = ['계정명','차변합계','차변건수','대변합계','대변건수']
    stats.columns = base_cols + (['전표개수'] if jkey_acc in df.columns else [])
    stats['최대금액'] = stats[['차변합계','대변합계']].max(axis=1)
    stats = stats.sort_values('최대금액', ascending=False).drop(columns=['최대금액'])
    return {'간단': simple, '통계': stats}


# ── 6. 사원별 집계 ────────────────────────────────────────────────────────────
def analyze_employee_summary(df: pd.DataFrame, params_list: list) -> pd.DataFrame:
    emp_col = next(
        (c for c in df.columns if any(n in str(c) for n in ['사원명','작성자','사용자','User','Employee'])),
        None)
    if emp_col is None:
        return pd.DataFrame({'오류':['사원명 컬럼 없음. 컬럼 목록: ' + str(list(df.columns))]})
    df_emp = df[df[emp_col].notna() & (df[emp_col].astype(str).str.strip() != '')].copy()
    if df_emp.empty: return pd.DataFrame({'오류':['사원명 데이터 없음']})

    jid = (COL_JOURNAL_KEY if COL_JOURNAL_KEY in df.columns
           else COL_JOURNAL_ID if COL_JOURNAL_ID in df.columns else None)
    rows = []
    for emp in sorted(df_emp[emp_col].astype(str).unique()):
        sub   = df_emp[df_emp[emp_col].astype(str) == emp]
        d_sub = sub[sub[COL_DEBIT]  != 0] if COL_DEBIT  in sub.columns else pd.DataFrame()
        c_sub = sub[sub[COL_CREDIT] != 0] if COL_CREDIT in sub.columns else pd.DataFrame()
        dagg  = {COL_DEBIT:'sum'}
        cagg  = {COL_CREDIT:'sum'}
        if jid: dagg[jid]='nunique'; cagg[jid]='nunique'
        dg = d_sub.groupby(COL_ACCOUNT).agg(dagg).reset_index() if not d_sub.empty else pd.DataFrame()
        cg = c_sub.groupby(COL_ACCOUNT).agg(cagg).reset_index() if not c_sub.empty else pd.DataFrame()
        for i in range(max(len(dg), len(cg), 1)):
            row = {'사원명': emp if i == 0 else ''}
            if i < len(dg):
                row['차변계정명'] = dg.iloc[i][COL_ACCOUNT]
                row['차변금액']   = dg.iloc[i][COL_DEBIT]
                row['차변전표수'] = int(dg.iloc[i][jid]) if jid and jid in dg.columns else ''
            else:
                row.update({'차변계정명':'','차변금액':0,'차변전표수':''})
            if i < len(cg):
                row['대변계정명'] = cg.iloc[i][COL_ACCOUNT]
                row['대변금액']   = cg.iloc[i][COL_CREDIT]
                row['대변전표수'] = int(cg.iloc[i][jid]) if jid and jid in cg.columns else ''
            else:
                row.update({'대변계정명':'','대변금액':0,'대변전표수':''})
            rows.append(row)
    return pd.DataFrame(rows)


# ── 7. 일자차이 분석 ──────────────────────────────────────────────────────────
def analyze_date_difference(df: pd.DataFrame, params_list: list) -> dict:
    days_threshold = None
    for p in params_list:
        v = p.get('기준일수', p.get('일수'))
        if v is not None:
            try: days_threshold = int(float(v)); break
            except (TypeError, ValueError): pass
    if not days_threshold or days_threshold <= 0:
        return {'일자차이분석': pd.DataFrame({'안내':['기준일수 파라미터가 없거나 0 이하입니다.']})}

    reg_names = ['등록일자','등록일','작성일자','작성일','생성일자','입력일자','입력일']
    reg_col = next((c for c in df.columns if any(n in str(c) for n in reg_names)), None)
    if reg_col is None:
        return {'일자차이분석': pd.DataFrame({'오류':['등록일자 컬럼 없음',
                                                       f'컬럼: {list(df.columns[:15])}']})}

    df2 = df[(df[COL_DATE].notna()) & (df[reg_col].notna())].copy()
    if df2.empty:
        return {'일자차이분석': pd.DataFrame({'오류':['전표일자 또는 등록일자 없음']})}

    df2['일자차이'] = (df2[reg_col] - df2[COL_DATE]).dt.days
    filtered = df2[df2['일자차이'] >= days_threshold].copy()
    if filtered.empty:
        return {'일자차이분석': pd.DataFrame({'결과':[f'{days_threshold}일 이상 차이 전표 없음']})}

    jkey = COL_JOURNAL_KEY if COL_JOURNAL_KEY in filtered.columns else COL_JOURNAL_ID
    j_sum = filtered.groupby(jkey).agg(
        전표번호=(COL_JOURNAL_ID, 'first'),
        전표일자=(COL_DATE, 'first'),
        등록일자=(reg_col, 'first'),
        일자차이=('일자차이', 'first'),
        계정명=(COL_ACCOUNT, lambda x: ', '.join(x.unique()[:5])),
        차변합계=(COL_DEBIT, 'sum'),
        대변합계=(COL_CREDIT, 'sum'),
    ).reset_index(drop=True).sort_values('일자차이', ascending=False)

    detail = filtered.sort_values(['일자차이', COL_JOURNAL_ID], ascending=[False, True])
    dc = [c for c in ['구분', COL_JOURNAL_ID, COL_DATE, reg_col, '일자차이',
                       COL_ACCOUNT, COL_DEBIT, COL_CREDIT, COL_CLIENT, COL_DESC] if c in detail.columns]
    return {'일자차이_요약': j_sum, '일자차이_상세': detail[dc]}


# ── 8. 상대계정 분석 ──────────────────────────────────────────────────────────
def analyze_counterpart(df: pd.DataFrame, params_list: list) -> dict:
    out = {}
    for p in params_list:
        acct      = _nv(p.get('계정과목',''))
        direction = (_nv(p.get('금액열',''), blank_vals=('nan','none',''))
                     or _nv(p.get('구분',''), blank_vals=('nan','none',''))
                     or '차변')
        if direction not in ('차변','대변'): direction = '차변'
        if not acct: continue

        # 그룹기준열: 파라미터에서 읽고, 없으면 전표그룹키(전표일자+전표번호) 사용
        # (전표번호 단독은 회사에 따라 전표일자별로 재사용되는 순번일 수 있어 신뢰 불가 — 2026-08-12)
        default_group_col = COL_JOURNAL_KEY if COL_JOURNAL_KEY in df.columns else COL_JOURNAL_ID
        group_col_name = _nv(p.get('그룹기준열', ''), blank_vals=('nan', 'none', ''))
        if group_col_name == COL_JOURNAL_ID and COL_JOURNAL_KEY in df.columns:
            # "전표번호로 묶어라"는 지정의 실제 의도는 "같은 전표 단위로 묶어라"이므로
            # 전표그룹키가 있으면 그쪽을 우선한다 (전표번호 단독은 신뢰 불가 — 2026-08-12)
            group_col = COL_JOURNAL_KEY
        elif group_col_name:
            matched_col = next((c for c in df.columns
                                if c.strip() == group_col_name
                                or group_col_name in c), None)
            if matched_col is None:
                print(f'    [경고] 그룹기준열 "{group_col_name}" 컬럼 없음 → 전표그룹키로 대체')
                group_col = default_group_col
            else:
                group_col = matched_col
        else:
            group_col = default_group_col

        tcol  = COL_DEBIT if direction == '차변' else COL_CREDIT
        mask  = _account_match_flexible(df[COL_ACCOUNT], acct) & (df[tcol] != 0)
        target = df[mask]
        if target.empty: continue
        jids    = target[group_col].unique()
        related = df[df[group_col].isin(jids)].copy()
        # 지정 방향의 반대 측(상대계정) 금액만 집계
        counter_col = COL_CREDIT if direction == '차변' else COL_DEBIT
        summary = (related[related[counter_col] != 0]
                   .groupby(COL_ACCOUNT)[[counter_col]]
                   .agg(['sum','count']).reset_index())
        summary.columns = ['상대계정', '금액', '거래 건수']
        summary = summary.sort_values('금액', ascending=False).reset_index(drop=True)
        total_amt = summary['금액'].sum()
        # 비율은 금액 기준(상대계정 금액 합계 대비 각 상대계정 금액의 비중)
        summary['비율(%)'] = (summary['금액'] / total_amt * 100).round(2) if total_amt else 0
        summary.insert(0, '순위', range(1, len(summary) + 1))
        summary = summary[['순위', '상대계정', '거래 건수', '금액', '비율(%)']]

        sname = _safe_sheet(f'{re.sub(r"[^가-힣a-zA-Z0-9]","",acct)[:18]}_{"차" if direction == "차변" else "대"}')
        out[sname] = summary
        out.setdefault('_legend_rows', {})[sname] = [
            ('분석 요약 정보', None),
            ('총 분석 계정', f'{acct} ({direction})'),
            ('총 거래 건수', len(target)),
            ('식별된 상대계정 수', len(summary)),
            ('', ''),
            ('상대계정 목록', None),
        ]
        out.setdefault('_number_format_cols', {})[sname] = {
            '거래 건수': '#,##0', '금액': '#,##0', '비율(%)': '0.00',
        }
    return out or {'상대계정분석': pd.DataFrame({'안내':['파라미터에 계정과목이 없습니다.']})}


# ── 27. 감가상각/평가손익분석 (Phase 1: 상대계정 매칭) ─────────────────────────
def analyze_depreciation_valuation(df: pd.DataFrame, params_list: list) -> dict:
    """감가상각비·외화환산손익·평가손익·대손상각비 등 손익 계정의 상대계정 금액을
    8번 상대계정분석과 동일한 로직(전표 단위 매칭)으로 추출. (Phase 1)
    이어서 '감가상각_유형자산롤포워드' 파라미터 시트가 있으면 유형자산계정별
    취득원가·감가상각누계액 기초/당기증가/당기감소/기말 표를 추가한다. (Phase 2)
    '유형자산_처분손익' 파라미터 시트가 있으면 처분 건별 유형자산처분손익명세서를
    추가한다. (Phase 3)
    """
    out = analyze_counterpart(df, params_list)
    dep_summary = _depreciation_counterpart_summary(df, params_list)
    out.update(_depreciation_rollforward(df, dep_summary))
    out.update(_disposal_schedule(df))
    return out


def _depreciation_counterpart_summary(df: pd.DataFrame, params_list: list) -> pd.DataFrame:
    """감가상각비류 계정(제조원가/판관비/리스/국고보조금 등 세부계정 전부) 전표 단위
    상대계정(대변) 합계를 '전표 1건당 1회'만 집계한다.

    왜 필요한가
    -----------
    이전에는 Phase 1에서 만든 계정별 '상대_감가상각비*' 시트를 그대로 하나씩 더해
    감가상각누계액의 당기감가상각비를 구했는데, 한 회사가 월별 감가상각을 세부계정
    (감가상각비(제)/감가상각비[판관비]/감가상각비(국) 등) 구분 없이 전표 1건에 묶어서
    계상하면, 그 전표의 대변(감가상각누계액 증가)이 세부계정 수만큼(예: 3개 세부계정이
    한 전표에 같이 있으면 3배) 중복 합산되는 문제가 있었다(2026-09-01 발견 — 감가상각비
    (제)/(리스)/plain/(국) 계정명 정리 작업 중 감가상각누계액(건물) 당기증가가 실제의
    3배로 나오는 것을 확인).
    이 함수는 파라미터의 모든 감가상각비류 계정을 먼저 하나의 마스크로 합쳐 대상 전표
    집합(전표그룹키)을 중복 없이 구한 뒤, 그 전표들의 대변만 한 번씩 집계하므로 세부
    계정이 몇 개든, 같은 전표를 공유하든 안 하든 항상 정확한 합계가 나온다.
    """
    default_group_col = COL_JOURNAL_KEY if COL_JOURNAL_KEY in df.columns else COL_JOURNAL_ID
    combined_mask = pd.Series(False, index=df.index)
    for p in params_list:
        acct = _nv(p.get('계정과목', ''))
        if not acct:
            continue
        direction = (_nv(p.get('금액열', ''), blank_vals=('nan', 'none', ''))
                     or _nv(p.get('구분', ''), blank_vals=('nan', 'none', ''))
                     or '차변')
        if direction not in ('차변', '대변'):
            direction = '차변'
        tcol = COL_DEBIT if direction == '차변' else COL_CREDIT
        combined_mask |= _account_match_flexible(df[COL_ACCOUNT], acct) & (df[tcol] != 0)
    if not combined_mask.any():
        return pd.DataFrame(columns=['상대계정명', '대변합계'])
    jids = df.loc[combined_mask, default_group_col].unique()
    related = df[df[default_group_col].isin(jids)]
    summary = (related[related[COL_CREDIT] != 0]
               .groupby(COL_ACCOUNT)[[COL_CREDIT]].sum().reset_index())
    summary.columns = ['상대계정명', '대변합계']
    return summary


def _depreciation_rollforward(df: pd.DataFrame, dep_summary: pd.DataFrame) -> dict:
    """유형자산계정별 취득원가·감가상각누계액 롤포워드.

    취득원가        : 기초 + 당기증가(대체+기타) - 당기감소(대체+기타) = 기말
    감가상각누계액  : 기초 + 당기감가상각비(_depreciation_counterpart_summary 전표단위
                      중복제거 집계분) + 당기증가_대체
                      - 당기감소_대체 - 당기감소_기타 + 수동조정 = 기말
    - '대체'분: 파라미터의 대체상대계정과 같은 전표에서 함께 나타나는 금액만 전표 매칭으로
      분리(예: 건물→투자부동산_건물 계정대체, 건설중인자산→본계정 완성대체).
    - 감가상각누계액의 '당기증가'는 감가상각비 상대계정 매칭분(정상적인 상각)과 대체 매칭분만
      코드로 잡고, 그 외(예: 손상차손환입 등)는 '미매칭차이' 컬럼에 남겨 감사인이 확인 후
      수동조정 컬럼에 직접 입력하도록 한다 — 모든 대변 조정을 자동으로 상각비로 잡지 않기
      위한 의도적 설계(8-6차 세션 요청사항).
    기초잔액은 data/previous의 전기 계정별_거래처별명세 파일이 있을 때만 채우고,
    없으면 공란(None)으로 둔다 (분개장에서 역산하지 않음).
    """
    global _COMPANY_DIR
    if _COMPANY_DIR is None:
        return {}

    task_path = os.path.join(_COMPANY_DIR, f'task_list_{os.path.basename(_COMPANY_DIR)}.xlsx')
    if not os.path.isfile(task_path):
        return {}
    sheet_name = '감가상각_유형자산롤포워드'
    try:
        xl = pd.ExcelFile(task_path)
        if sheet_name not in xl.sheet_names:
            return {}
        pairs = pd.read_excel(xl, sheet_name=sheet_name).dropna(how='all')
    except Exception:
        return {}
    if '실행여부' in pairs.columns:
        flag = pairs['실행여부'].astype(str).str.strip().str.upper()
        pairs = pairs[flag.isin(['Y', 'O'])]
    if pairs.empty:
        return {}

    # 전기명세 파일 (있으면 기초잔액용)
    prev_file = _find_prev_detail_file(os.path.join(_COMPANY_DIR, 'data', 'previous'))
    prev_xl = pd.ExcelFile(prev_file) if prev_file else None
    # data/previous 전기명세 파일이 없거나 해당 계정 시트가 없을 때를 대비해, 당기
    # 계정별원장(data/current)에 이미 있는 기초잔액(전기이월/기초잔액 행)을 대체
    # 소스로 사용 — 별도의 전기 파일을 준비하지 않아도 당기 계정별원장만 업로드돼
    # 있으면 기초잔액이 채워지도록 함 (2026-09-01, blue sky 문의)
    current_ledger_balances = _current_ledger_open_balances(_COMPANY_DIR)

    def _open_balance(acct_name: str):
        v = _prev_balance_total(prev_xl, acct_name)
        return v if v is not None else _current_ledger_open_balance(current_ledger_balances, acct_name)

    # _depreciation_counterpart_summary()의 전표단위 중복제거 집계에서
    # {감가상각누계액계정명: 당기감가상각비} 조회 테이블 구성
    dep_lookup: dict = {}
    if dep_summary is not None and not dep_summary.empty:
        for _, r in dep_summary.iterrows():
            key = str(r['상대계정명']).strip()
            dep_lookup[key] = dep_lookup.get(key, 0) + (r['대변합계'] or 0)

    # 유형자산계정명 -> 감가상각누계액계정명 (대체상대계정의 상각누계액계정 역참조용)
    asset_to_dep: dict = {}
    for _, pr in pairs.iterrows():
        an = _nv(pr.get('유형자산계정명', ''))
        if an:
            asset_to_dep[an] = _nv(pr.get('감가상각누계액계정명', ''))

    def _period_sum(acct_name: str):
        # 유형자산·감가상각누계액계정명은 task_list에 직접 지정하는 정밀 계정명이므로
        # 완전일치만 사용 — 해당 기간 거래가 없으면(당기 취득/처분 없음) 0/0이 맞는
        # 정답이지, 이름이 겹치는 다른 계정으로 대체해서는 안 됨 (아래 주석 참고)
        mask = _account_match_exact(df[COL_ACCOUNT], acct_name)
        sub = df[mask]
        return sub[COL_DEBIT].sum(), sub[COL_CREDIT].sum()

    def _split_names(raw: str) -> list:
        if not raw:
            return []
        return [n.strip() for n in re.split(r'[,\n]', str(raw)) if n.strip()]

    def _transfer_amount(acct_name: str, counterpart_names, col: str):
        """acct_name 계정의 col(차변/대변) 중, 같은 전표번호에 counterpart_names(리스트 또는
        문자열, 콤마로 복수 지정 가능) 계정 중 하나라도 함께 나타나는 금액만 전표 단위로
        매칭해 집계 (계정대체 분리용). 예: 건물은 건설중인자산에서 들어오고 투자부동산_건물로
        나가는 두 방향이 동시에 있을 수 있으므로 상대계정을 복수로 받는다."""
        names = counterpart_names if isinstance(counterpart_names, list) else _split_names(counterpart_names)
        names = [n for n in names if n]
        if not names:
            return 0
        mask_this = _account_match_exact(df[COL_ACCOUNT], acct_name) & (df[col] != 0)
        if not mask_this.any():
            return 0
        counterpart_mask = pd.Series(False, index=df.index)
        for n in names:
            counterpart_mask = counterpart_mask | _account_match_exact(df[COL_ACCOUNT], n)
        jkey = COL_JOURNAL_KEY if COL_JOURNAL_KEY in df.columns else COL_JOURNAL_ID
        valid_jids = set(df.loc[counterpart_mask, jkey].unique())
        sub = df[mask_this & df[jkey].isin(valid_jids)]
        return sub[col].sum()

    def _manual_num(p, col):
        v = pd.to_numeric(p.get(col, 0), errors='coerce')
        return 0 if pd.isna(v) else v

    rows = []
    for _, p in pairs.iterrows():
        asset_acct = _nv(p.get('유형자산계정명', ''))
        dep_acct   = _nv(p.get('감가상각누계액계정명', ''))
        transfer_partner = _nv(p.get('대체상대계정', ''), blank_vals=('nan', 'none', ''))
        cost_manual = _manual_num(p, '취득원가_수동조정')
        dep_manual  = _manual_num(p, '상각누계액_수동조정')
        if not asset_acct:
            continue

        a_incr_total, a_decr_total = _period_sum(asset_acct)
        a_incr_xfer = _transfer_amount(asset_acct, transfer_partner, COL_DEBIT)
        a_decr_xfer = _transfer_amount(asset_acct, transfer_partner, COL_CREDIT)
        a_incr_etc  = a_incr_total - a_incr_xfer
        a_decr_etc  = a_decr_total - a_decr_xfer
        a_open  = _open_balance(asset_acct)
        a_close = (a_open + a_incr_xfer + a_incr_etc - a_decr_xfer - a_decr_etc + cost_manual
                   if a_open is not None else None)

        row = {
            '유형자산계정': asset_acct,
            '취득원가_기초': a_open,
            '취득원가_당기증가_대체': a_incr_xfer, '취득원가_당기증가_기타': a_incr_etc,
            '취득원가_당기감소_대체': a_decr_xfer, '취득원가_당기감소_기타': a_decr_etc,
            '취득원가_수동조정': cost_manual,
            '취득원가_기말': a_close,
        }

        if dep_acct:
            d_debit_total, d_credit_total = _period_sum(dep_acct)  # 차변=감소(전체), 대변=증가(전체)
            d_dep_expense = dep_lookup.get(dep_acct, 0)             # 당기감가상각비(감가상각비 매칭분)
            # 대체상대계정(복수 가능) 각각의 감가상각누계액계정을 역참조해서 상각누계액 대체 매칭에 사용
            dep_partner_accts = [asset_to_dep.get(n, '') for n in _split_names(transfer_partner)]
            dep_partner_accts = [d for d in dep_partner_accts if d]
            d_incr_xfer = _transfer_amount(dep_acct, dep_partner_accts, COL_CREDIT)
            d_decr_xfer = _transfer_amount(dep_acct, dep_partner_accts, COL_DEBIT)
            d_decr_etc  = d_debit_total - d_decr_xfer
            d_open  = _open_balance(dep_acct)
            d_unexplained = d_credit_total - d_dep_expense - d_incr_xfer
            d_close = (d_open + d_dep_expense + d_incr_xfer - d_decr_xfer - d_decr_etc + dep_manual
                       if d_open is not None else None)
            row.update({
                '감가상각누계액계정': dep_acct,
                '상각누계액_기초': d_open,
                '상각누계액_당기감가상각비': d_dep_expense,
                '상각누계액_당기증가_대체': d_incr_xfer,
                '상각누계액_당기감소_대체': d_decr_xfer,
                '상각누계액_당기감소_기타': d_decr_etc,
                '상각누계액_미매칭차이': d_unexplained,
                '상각누계액_수동조정': dep_manual,
                '상각누계액_기말': d_close,
            })
        rows.append(row)

    if not rows:
        return {}
    return {'유형자산_롤포워드': pd.DataFrame(rows)}


def _disposal_schedule(df: pd.DataFrame) -> dict:
    """유형자산 처분손익명세서 (Phase 3).

    '유형자산_처분손익' 파라미터 시트(처분이익계정명/처분손실계정명)가 있으면,
    그 계정이 등장한 전표(전표그룹키)마다 같은 전표에 있는 유형자산 취득원가·
    감가상각누계액 금액(전표그룹키 매칭, '감가상각_유형자산롤포워드' 시트의
    유형자산계정명/감가상각누계액계정명 쌍 기준)을 찾아 처분 건별로 한 줄씩 뽑는다.

    장부가액 = 취득원가_처분분 - 감가상각누계액_처분분
    처분손익 = 처분손익계정 순액(대변-차변, 이익이면 +, 손실이면 -)
    처분가액(역산) = 장부가액 + 처분손익

    한계: 개별 자산(고정자산대장 항목) 단위가 아니라 계정과목×전표 단위로만
    구분된다 — 한 전표에 여러 자산을 묶어 처분/폐기하면 그 전표 전체가 한 줄로 잡힘.
    """
    global _COMPANY_DIR
    if _COMPANY_DIR is None:
        return {}
    task_path = os.path.join(_COMPANY_DIR, f'task_list_{os.path.basename(_COMPANY_DIR)}.xlsx')
    if not os.path.isfile(task_path):
        return {}
    try:
        xl = pd.ExcelFile(task_path)
        if '유형자산_처분손익' not in xl.sheet_names or '감가상각_유형자산롤포워드' not in xl.sheet_names:
            return {}
        disp_params = pd.read_excel(xl, sheet_name='유형자산_처분손익').dropna(how='all')
        pairs = pd.read_excel(xl, sheet_name='감가상각_유형자산롤포워드').dropna(how='all')
    except Exception:
        return {}
    if '실행여부' in disp_params.columns:
        flag = disp_params['실행여부'].astype(str).str.strip().str.upper()
        disp_params = disp_params[flag.isin(['Y', 'O'])]
    if disp_params.empty:
        return {}

    asset_dep_pairs = []
    for _, pr in pairs.iterrows():
        an = _nv(pr.get('유형자산계정명', ''))
        dn = _nv(pr.get('감가상각누계액계정명', ''))
        if an:
            asset_dep_pairs.append((an, dn))
    if not asset_dep_pairs:
        return {}

    jkey = COL_JOURNAL_KEY if COL_JOURNAL_KEY in df.columns else COL_JOURNAL_ID

    rows = []
    for _, p in disp_params.iterrows():
        gain_acct = _nv(p.get('처분이익계정명', ''), blank_vals=('nan', 'none', ''))
        loss_acct = _nv(p.get('처분손실계정명', ''), blank_vals=('nan', 'none', ''))
        disp_accts = [a for a in (gain_acct, loss_acct) if a]
        if not disp_accts:
            continue
        # 이익계정·손실계정이 같은 전표에 함께 나타나는 경우(혼합 처분) 자산 금액이
        # 중복 집계되지 않도록, 두 계정을 하나로 합쳐서 전표 단위로 순액을 구한다
        mask = pd.Series(False, index=df.index)
        for a in disp_accts:
            mask = mask | _account_match_flexible(df[COL_ACCOUNT], a)
        sub = df[mask]
        if sub.empty:
            continue
        for jid, g in sub.groupby(jkey):
            pl_net = g[COL_CREDIT].sum() - g[COL_DEBIT].sum()
            disposal_date = g[COL_DATE].iloc[0] if COL_DATE in g.columns else None

            for asset_acct, dep_acct in asset_dep_pairs:
                a_mask = _account_match_flexible(df[COL_ACCOUNT], asset_acct)
                a_sub = df[a_mask & (df[jkey] == jid)]
                if a_sub.empty:
                    continue
                cost_decr = a_sub[COL_CREDIT].sum() - a_sub[COL_DEBIT].sum()
                dep_decr = 0
                if dep_acct:
                    d_mask = _account_match_flexible(df[COL_ACCOUNT], dep_acct)
                    d_sub = df[d_mask & (df[jkey] == jid)]
                    dep_decr = d_sub[COL_DEBIT].sum() - d_sub[COL_CREDIT].sum()
                book_value = cost_decr - dep_decr
                rows.append({
                    '전표그룹': jid,
                    '처분일자': disposal_date,
                    '유형자산계정': asset_acct,
                    '취득원가_처분분': cost_decr,
                    '감가상각누계액_처분분': dep_decr,
                    '장부가액': book_value,
                    '처분손익': pl_net,
                    '처분가액(역산)': book_value + pl_net,
                })

    if not rows:
        return {}
    result = pd.DataFrame(rows).sort_values(['처분일자', '유형자산계정']).reset_index(drop=True)
    return {'유형자산_처분손익명세': result}


# ── 9. 키워드 검색 ────────────────────────────────────────────────────────────
def analyze_keyword_search(df: pd.DataFrame, params_list: list) -> pd.DataFrame:
    keywords = [_nv(p.get('키워드','')) for p in params_list if _nv(p.get('키워드',''))]
    if not keywords: keywords = list(DEFAULT_KEYWORDS)
    if COL_DESC not in df.columns:
        return pd.DataFrame({'오류':['적요 컬럼 없음']})
    pattern = '|'.join(re.escape(k) for k in keywords)
    result  = df[df[COL_DESC].str.contains(pattern, na=False, regex=True)].copy()
    if result.empty:
        return pd.DataFrame({'결과':[f'검색어 없음: {", ".join(keywords)}']})
    result['AbsAmt'] = result[[COL_DEBIT, COL_CREDIT]].abs().max(axis=1)
    return result.sort_values('AbsAmt', ascending=False).drop(columns=['AbsAmt'])


# ── 10. 라운드넘버 분석 ───────────────────────────────────────────────────────
def analyze_round_numbers(df: pd.DataFrame, params_list: list) -> pd.DataFrame:
    ALL_UNITS = [100_000, 500_000, 1_000_000, 5_000_000, 10_000_000]
    records = []
    for p in params_list:
        acct     = _nv(p.get('계정과목',''))
        col_f    = _nv(p.get('금액열',''), blank_vals=('nan','none','')) or '차변'
        min_unit = _safe_float(p.get('최소금액'), 100_000.0)
        units    = [u for u in ALL_UNITS if u >= min_unit]
        sub      = df.copy()
        if acct and COL_ACCOUNT in sub.columns:
            sub = sub[sub[COL_ACCOUNT].astype(str).str.contains(acct, na=False)]
        amt_cols = [col_f] if col_f in ('차변','대변') and col_f in sub.columns \
                   else [c for c in ('차변','대변') if c in sub.columns]
        for col in amt_cols:
            work = sub[sub[col] != 0].copy()
            work['라운드단위'] = work[col].apply(
                lambda x: next((f'{u:,}원 배수' for u in sorted(units,reverse=True) if abs(x)%u==0), None))
            records.append(work[work['라운드단위'].notna()].assign(금액열=col))
    if not records: return pd.DataFrame({'결과':['라운드넘버 없음']})
    result  = pd.concat(records, ignore_index=True)
    amt_col = next((c for c in ('차변','대변','금액') if c in result.columns), None)
    out_cols = [c for c in ['구분', COL_DATE, COL_JOURNAL_ID, COL_ACCOUNT, '금액열', amt_col,
                             COL_DESC, COL_CLIENT, '라운드단위'] if c and c in result.columns]
    return result[out_cols].sort_values(amt_col, ascending=False) if amt_col else result[out_cols]


# ── 11. 특수관계자 분석 ───────────────────────────────────────────────────────
def _nonzero_count(s: pd.Series) -> int:
    """금액이 0이 아닌 줄 수 — 차변만 있는 줄이 대변건수에 잡히지 않게 (2026-11-13 blue sky 요청)."""
    return int((s.fillna(0) != 0).sum())


def analyze_related_party(df: pd.DataFrame, params_list: list) -> dict:
    parties = [_nv(p.get('거래처명','')) for p in params_list if _nv(p.get('거래처명',''))]
    if not parties:
        return {'특수관계자': pd.DataFrame({'안내':['task_list 특수관계자 시트에 거래처명을 입력하세요.']})}
    if COL_CLIENT not in df.columns:
        return {'특수관계자': pd.DataFrame({'오류':['거래처명 컬럼 없음']})}
    pattern = '|'.join(_related_party_pattern(p) for p in parties)
    related = df[df[COL_CLIENT].str.contains(pattern, na=False, regex=True)].copy()
    if related.empty:
        return {'특수관계자': pd.DataFrame({'결과':['해당 특수관계자 거래 없음']})}
    # 분석대상 '전체'면 당기·전기가 합산되던 문제 → 기간별로 나눠 표시 (2026-11-13 blue sky 요청).
    # 한 기간만 있으면 기존 형식 그대로.
    periods = ([p for p in ('당기', '전기') if p in set(related['구분'].astype(str))]
               if '구분' in related.columns else [])
    if len(periods) == 2:
        related['구분'] = pd.Categorical(related['구분'].astype(str), categories=periods)
        piv_d, piv_c = (related.pivot_table(index=[COL_ACCOUNT, '구분'], columns=COL_CLIENT, values=v,
                                            aggfunc='sum', fill_value=0, observed=False).reset_index()
                        for v in (COL_DEBIT, COL_CREDIT))
        g = related.groupby([COL_CLIENT, COL_ACCOUNT, '구분'], observed=False)[[COL_DEBIT, COL_CREDIT]]\
                   .agg(['sum', _nonzero_count])
        g.columns = ['차변합계', '차변건수', '대변합계', '대변건수']
        g = g.fillna(0).unstack('구분', fill_value=0)
        g = g[g.sum(axis=1) != 0]
        g[[c for c in g.columns if c[0].endswith('건수')]] = \
            g[[c for c in g.columns if c[0].endswith('건수')]].astype(int)
        g.columns = [f'{per}_{m}' for m, per in g.columns]
        order = [f'{per}_{m}' for per in periods for m in ('차변합계', '차변건수', '대변합계', '대변건수')]
        summary = g[order].reset_index().rename(columns={COL_CLIENT: '거래처명', COL_ACCOUNT: '계정명'})
        related = related.sort_values('구분', kind='stable')
        related['구분'] = related['구분'].astype(str)
        return {'차변피벗': piv_d, '대변피벗': piv_c, '거래처별요약': summary, '상세': related}
    piv_d = related.pivot_table(index=COL_ACCOUNT, columns=COL_CLIENT, values=COL_DEBIT,
                                 aggfunc='sum', fill_value=0).reset_index()
    piv_c = related.pivot_table(index=COL_ACCOUNT, columns=COL_CLIENT, values=COL_CREDIT,
                                 aggfunc='sum', fill_value=0).reset_index()
    summary = related.groupby([COL_CLIENT, COL_ACCOUNT])[[COL_DEBIT, COL_CREDIT]]\
                     .agg(['sum', _nonzero_count]).reset_index()
    summary.columns = ['거래처명','계정명','차변합계','차변건수','대변합계','대변건수']
    return {'차변피벗':   piv_d,
            '대변피벗':   piv_c,
            '거래처별요약': summary,
            '상세':       related}


# ── 12. 자산 vs 부채 교차 ────────────────────────────────────────────────────
def analyze_asset_liability_cross(df: pd.DataFrame, params_list: list) -> pd.DataFrame:
    assets = [_nv(p.get('계정과목','')) for p in params_list
              if str(p.get('구분','')).strip() == '자산' and _nv(p.get('계정과목',''))]
    liabs  = [_nv(p.get('계정과목','')) for p in params_list
              if str(p.get('구분','')).strip() == '부채' and _nv(p.get('계정과목',''))]
    if not assets or not liabs:
        return pd.DataFrame({'안내':['task_list 자산부채교차 시트에 구분(자산/부채)·계정과목을 입력하세요.']})
    am = pd.Series(False, index=df.index)
    for a in assets: am |= df[COL_ACCOUNT].str.contains(a, na=False, regex=False)
    lm = pd.Series(False, index=df.index)
    for l in liabs:  lm |= df[COL_ACCOUNT].str.contains(l, na=False, regex=False)
    adf = df[am & (df[COL_DEBIT]  != 0)]
    ldf = df[lm & (df[COL_CREDIT] != 0)]
    if adf.empty or ldf.empty: return pd.DataFrame({'결과':['교차 데이터 없음']})
    ga = adf.groupby(COL_CLIENT).agg({COL_DEBIT:'sum',  COL_ACCOUNT: lambda x: ','.join(set(x))}).reset_index()
    gl = ldf.groupby(COL_CLIENT).agg({COL_CREDIT:'sum', COL_ACCOUNT: lambda x: ','.join(set(x))}).reset_index()
    ga.columns = ['거래처명','자산_금액','자산_계정']
    gl.columns = ['거래처명','부채_금액','부채_계정']
    merged = pd.merge(ga, gl, on='거래처명', how='inner').sort_values('자산_금액', ascending=False)
    return merged if not merged.empty else pd.DataFrame({'결과':['동시 발생 거래처 없음']})


# ── 13. 매출 vs 비용 교차 ────────────────────────────────────────────────────
def analyze_revenue_expense_cross(df: pd.DataFrame, params_list: list) -> pd.DataFrame:
    COST_COL = '비용구분'
    has_cost_col = COST_COL in df.columns

    def _cost_flag(p):
        key = next((k for k in p.keys() if '비용구분' in str(k)), None)
        return has_cost_col and bool(key) and \
            _nv(str(p.get(key, '')), blank_vals=('nan','none','')).strip().upper() in ('Y', 'O', 'TRUE')

    # '매출' 외에 '수익'도 매출측 구분값으로 허용 (2026-08-31 graphy에서 '수익'으로
    # 기재해 매칭 실패 확인 — 매출/수익은 회사마다 혼용되는 표기라 둘 다 인정)
    # 비용구분(선택, samdong 등 원장에 '비용구분'(판관/제조 등) 컬럼이 있는 회사 전용):
    # 행별로 Y 지정 시 해당 계정의 상세를 비용구분별로도 나눠서 추출
    rev_targets = [(_nv(p.get('계정과목','')), _cost_flag(p)) for p in params_list
                   if str(p.get('구분','')).strip() in ('매출','수익') and _nv(p.get('계정과목',''))]
    exp_targets = [(_nv(p.get('계정과목','')), _cost_flag(p)) for p in params_list
                   if str(p.get('구분','')).strip() == '비용' and _nv(p.get('계정과목',''))]
    if not rev_targets or not exp_targets:
        return pd.DataFrame(
            {'안내':['task_list 매출비용교차 시트에 구분(매출/비용)·계정과목을 입력하세요.']})
    revs = [a for a, _ in rev_targets]
    exps = [a for a, _ in exp_targets]
    rm = pd.Series(False, index=df.index)
    for r in revs: rm |= df[COL_ACCOUNT].str.contains(r, na=False, regex=False)
    em = pd.Series(False, index=df.index)
    for e in exps: em |= df[COL_ACCOUNT].str.contains(e, na=False, regex=False)
    rdf = df[rm & (df[COL_CREDIT] != 0)]
    edf = df[em & (df[COL_DEBIT]  != 0)]
    if rdf.empty or edf.empty:
        return pd.DataFrame({'결과':['매출 또는 비용 데이터 없음']})

    def _account_client_detail(sub_df, targets, value_col, col_sum, col_count):
        split_accts = [a for a, f in targets if f]
        if split_accts:
            mask = pd.Series(False, index=sub_df.index)
            for a in split_accts: mask |= sub_df[COL_ACCOUNT].str.contains(a, na=False, regex=False)
            sub_df = sub_df.copy()
            sub_df[COST_COL] = np.where(mask, sub_df[COST_COL].astype(str).str.strip(), '')
            grp = sub_df.groupby([COL_CLIENT, COL_ACCOUNT, COST_COL])[value_col].agg(['sum', 'count'])
        else:
            grp = sub_df.groupby([COL_CLIENT, COL_ACCOUNT])[value_col].agg(['sum', 'count'])
        grp.columns = [col_sum, col_count]
        return grp

    # 계정별 상세(건수/금액)를 매출·비용 각각 거래처×계정(×비용구분, 지정 시) 단위로
    # 집계 (2026-08-31 요청: 비용 계정을 옆으로 쭉 펼친 넓은 표라 보기 어려움 →
    # 매출계정/비용계정을 각각 한 줄씩 세로로 나열하고, 같은 거래처끼리는 두 목록을
    # 나란히(짧은 쪽은 빈칸) 배치)
    r_detail = _account_client_detail(rdf, rev_targets, COL_CREDIT, '매출계정별금액', '매출계정별건수')
    e_detail = _account_client_detail(edf, exp_targets, COL_DEBIT, '비용계정별금액', '비용계정별건수')
    r_total = rdf.groupby(COL_CLIENT)[COL_CREDIT].agg(['sum', 'count'])
    r_total.columns = ['매출합계금액', '매출합계건수']
    e_total = edf.groupby(COL_CLIENT)[COL_DEBIT].agg(['sum', 'count'])
    e_total.columns = ['비용합계금액', '비용합계건수']

    common = set(r_detail.index.get_level_values(0)) & set(e_detail.index.get_level_values(0))
    if not common:
        return pd.DataFrame({'결과':['동시 발생 거래처 없음']})
    # 매출합계금액 내림차순 — 거래처명 열을 첫 행만 채우므로(아래) 행을 만든 뒤 다시
    # 정렬하면 빈칸 거래처명 때문에 그룹이 깨져 여기서 미리 순서를 정한다
    clients = r_total.loc[list(common), '매출합계금액'].sort_values(ascending=False).index.tolist()

    r_has_cost = COST_COL in r_detail.index.names
    e_has_cost = COST_COL in e_detail.index.names

    rows = []
    for cli in clients:
        r_sub = r_detail.loc[[cli]].sort_values('매출계정별금액', ascending=False).reset_index()
        e_sub = e_detail.loc[[cli]].sort_values('비용계정별금액', ascending=False).reset_index()
        for i in range(max(len(r_sub), len(e_sub))):
            # 거래처명·합계 열은 그룹 첫 행에만 표시(2026-08-31 요청: 매 행 반복이 보기
            # 불편함) — 나머지 행은 빈칸으로 두어 그룹 경계만 시각적으로 드러나게 함
            first = (i == 0)
            row = {
                '거래처명':      cli if first else '',
                '매출계정':      r_sub.loc[i, COL_ACCOUNT]    if i < len(r_sub) else '',
                '매출계정별건수': r_sub.loc[i, '매출계정별건수'] if i < len(r_sub) else '',
                '매출계정별금액': r_sub.loc[i, '매출계정별금액'] if i < len(r_sub) else '',
                '매출합계건수':  r_total.loc[cli, '매출합계건수'] if first else '',
                '매출합계금액':  r_total.loc[cli, '매출합계금액'] if first else '',
                '비용계정':      e_sub.loc[i, COL_ACCOUNT]    if i < len(e_sub) else '',
                '비용계정별건수': e_sub.loc[i, '비용계정별건수'] if i < len(e_sub) else '',
                '비용계정별금액': e_sub.loc[i, '비용계정별금액'] if i < len(e_sub) else '',
                '비용합계건수':  e_total.loc[cli, '비용합계건수'] if first else '',
                '비용합계금액':  e_total.loc[cli, '비용합계금액'] if first else '',
            }
            if r_has_cost:
                row['매출_비용구분'] = r_sub.loc[i, COST_COL] if i < len(r_sub) else ''
            if e_has_cost:
                row['비용_비용구분'] = e_sub.loc[i, COST_COL] if i < len(e_sub) else ''
            rows.append(row)

    cols = ['거래처명', '매출계정']
    if r_has_cost: cols.append('매출_비용구분')
    cols += ['매출계정별건수', '매출계정별금액', '매출합계건수', '매출합계금액', '비용계정']
    if e_has_cost: cols.append('비용_비용구분')
    cols += ['비용계정별건수', '비용계정별금액', '비용합계건수', '비용합계금액']
    result = pd.DataFrame(rows, columns=cols)
    return result


# ── 14. 심층분석 (계정별 Top) ─────────────────────────────────────────────────
def analyze_top_accounts(df: pd.DataFrame, params_list: list) -> dict:
    config = []
    for p in params_list:
        acct = _nv(p.get('계정과목',''))
        if not acct: continue
        top_n = int(_safe_float(p.get('개수', p.get('top_n', 10)), 10))
        direction = _nv(p.get('금액열',''), blank_vals=('nan','none','')) or 'both'
        if direction not in ('차변','대변','both'): direction = 'both'
        config.append((acct, top_n, direction))
    if not config: return {'심층분석': pd.DataFrame({'안내':['계정과목 파라미터가 없습니다.']})}

    gc = _get_gubun_col(df)
    has_g = gc is not None
    out = {}

    for idx, (acct_name, top_n, direction) in enumerate(config, 1):
        filtered = df[df[COL_ACCOUNT].str.contains(acct_name, na=False, regex=False)]
        if filtered.empty: continue
        sname     = _safe_sheet(f'Top_{idx}_{re.sub(r"[^가-힣a-zA-Z0-9]","",acct_name)[:16]}')
        grp_cols  = [gc, COL_CLIENT] if has_g else [COL_CLIENT]
        both_dir  = direction == 'both'

        def _top_side(rows_df, cnt_label, amt_label, suffix):
            if rows_df.empty or COL_CLIENT not in df.columns:
                return pd.DataFrame()
            # sort_values→head→reset_index 순서가 중요: reset_index를 먼저 하면
            # 정렬 전 groupby 순서의 인덱스가 그대로 남아, 나중에 다른 쪽 표와
            # axis=1로 나란히 붙일 때 "순위"가 아니라 이 잔재 인덱스로 정렬돼버려
            # 서로 무관한 거래처가 같은 행에 섞이는 버그가 있었다(2026-09-09
            # samdong Top_1_외상매출금에서 blue sky가 발견). sort+head를 먼저 끝내고
            # 마지막에 reset_index를 호출해야 0..N-1이 실제 순위 순서가 된다.
            t = (rows_df.groupby(grp_cols)[amt_label[0]].agg(['count', 'sum'])
                        .sort_values('sum', ascending=False)
                        .head(top_n)
                        .reset_index())
            rn = {grp_cols[-1]: f'거래처명{suffix}', 'count': cnt_label, 'sum': amt_label[1]}
            if has_g: rn[gc] = f'구분{suffix}'
            return t.rename(columns=rn)

        debit_top = pd.DataFrame()
        if direction in ('차변', 'both'):
            d_rows = filtered[filtered[COL_DEBIT] != 0]
            debit_top = _top_side(d_rows, '전표수(차)', (COL_DEBIT, '차변금액'),
                                   '(차)' if both_dir else '')

        credit_top = pd.DataFrame()
        if direction in ('대변', 'both'):
            c_rows = filtered[filtered[COL_CREDIT] != 0]
            credit_top = _top_side(c_rows, '전표수(대)', (COL_CREDIT, '대변금액'),
                                    '(대)' if both_dir else '')

        # 차변 Top10 / 대변 Top10은 서로 다른 거래처일 수 있어 거래처명으로 억지로
        # 맞추지 않고, 순위(1~top_n)끼리만 나란히 배치한다 — 같은 행이라고 같은
        # 거래처라는 뜻은 아님 (2026-09-09 blue sky 요청, 가로 배치안 채택).
        if both_dir:
            parts = [p for p in (debit_top, credit_top) if not p.empty]
            combined = pd.concat(parts, axis=1) if parts else pd.DataFrame()
        elif direction == '차변':
            combined = debit_top
        else:
            combined = credit_top

        if not combined.empty:
            combined.insert(0, '계정명', acct_name)
            out[sname] = combined

    return out or {'심층분석': pd.DataFrame({'결과':['데이터 없음']})}


# ── 15. 감사샘플링 ────────────────────────────────────────────────────────────
# 2026-10-22 개편: 예전 'AI계정별분석'(AI 자료 준비용 금액상위 10% 마스킹 샘플)은 26번이
# 스마트샘플링·익명화를 직접 하게 되면서 역할이 겹쳐, 감사증빙 대조용 샘플 추출 메뉴로 교체
# (JS앱 '감사 샘플링' 화면 기준 — 이미지/감사샘플링_예시화면.png).
# 샘플 단위는 해당 계정의 전표 '줄'(같은 전표의 상대계정 줄은 뽑지 않고 '상대계정' 열에 참고로만
# 표시 — 예: 비품 취득 테스트 시 보통예금·미지급금 줄이 섞이지 않게, blue sky 결정).
#
# 처리 순서: 모집단(계정·기간·금액타입) → 개별유의금액 이상 전수(샘플크기와 별도)
#           → 이상거래 우선 포함(샘플크기에 포함) → 나머지를 선택한 방법으로 추출.
_SAMPLING_METHODS = ('MUS', '체계적', '무작위', '금액상위')
# 15번 비용구분 통합 시트명. '매출'은 2026-12-08 blue sky 요청으로 추가 — 매출 계정을 '매출'
# 시트 하나로 모음(모집단 필터 없이 배치 기준으로만 사용). 시트 순서는 이 dict 순서.
_COST_SHEET_NAMES = {'매출': '매출', '판관': '판관비', '제조': '제조경비'}
_COST_GROUP_ONLY = {'매출'}   # 원장 비용구분 컬럼으로 거르지 않고 시트 배치만 하는 값
_SAMPLING_SEED = 42                 # 재실행 시 같은 샘플 (조서 재현성)
_SAMPLING_DEFAULT_SIZE = 30
_SAMPLING_ANOMALY_CAP = 0.20        # 이상거래 우선 포함은 샘플크기의 20%까지
# MUS 통계표(오류 0건 기대 기준) 신뢰계수(RF)·확장계수(EF)
_MUS_FACTORS = {0.90: (2.31, 1.5), 0.95: (3.00, 1.6), 0.99: (4.61, 1.9)}
_EVIDENCE_COLS = ['증빙종류', '증빙확인(O/X)', '승인확인(O/X)', '예외사항', '확인자']


def _sampling_param_amount(v):
    """'500,000,000' / 5e8 / 빈칸 → float 또는 None."""
    f = _ai_param_num(v, None)
    return None if f is None else float(f)


def _sampling_param_date(v):
    if v is None or (isinstance(v, float) and pd.isna(v)) or str(v).strip() in ('', 'nan', 'NaT'):
        return None
    d = pd.to_datetime(v, errors='coerce')
    return None if pd.isna(d) else d


def _sampling_mus_size(book_value, conf, tm, em):
    """통계표 기반 MUS 샘플크기: n = BV×RF / (TM − EM×EF). (크기, 근거문구) 반환."""
    level = min(_MUS_FACTORS, key=lambda k: abs(k - conf))
    rf, ef = _MUS_FACTORS[level]
    denom = tm - em * ef
    if denom <= 0:
        raise ValueError(f'허용왜곡표시({tm:,.0f})가 예상왜곡표시×확장계수({em * ef:,.0f})보다 커야 함')
    n = int(np.ceil(book_value * rf / denom))
    basis = (f'통계표: 모집단금액 {book_value:,.0f} × 신뢰계수 {rf} ÷ (허용왜곡표시 {tm:,.0f} − '
             f'예상왜곡표시 {em:,.0f} × 확장계수 {ef}) = {n}건 (신뢰수준 {level:.0%})')
    return n, basis, {'level': level, 'rf': rf, 'ef': ef, 'bv': book_value, 'tm': tm, 'em': em,
                      'input_conf': conf}


def _sampling_stat_table(acct_label: str, key_n: int, key_amt, mus: dict, n: int) -> pd.DataFrame:
    """통계표사용=Y 계정의 샘플크기 산정표 + MUS 통계표(샘플 시트 오른쪽에 붙임, 2026-11-11 blue sky 요청)."""
    lv = mus['level']
    rows = [
        ('[샘플크기 산정]', '', ''),
        ('대상', acct_label, ''),
        ('모집단금액(개별유의 전수 제외)', mus['bv'],
         f'개별유의금액 {key_amt:,.0f}원 이상 {key_n}건 제외' if key_amt else '개별유의금액 미지정'),
        ('신뢰수준', f'{lv:.0%}',
         '' if abs(mus['input_conf'] - lv) < 1e-9 else f"입력 {mus['input_conf']:.0%} → 가장 가까운 통계표 수준 적용"),
        ('신뢰계수(RF)', mus['rf'], '통계표(왜곡표시 0건 기준 — 예상왜곡표시는 EM×EF로 별도 반영)'),
        ('허용왜곡표시(TM)', mus['tm'], '수행중요성금액으로 설정함'),
        ('예상왜곡표시(EM)', mus['em'],
         '전기 수정사항 없음, 통제 테스트 결과 효과적, 당기 변화 없음 → 위험평가에 근거해 TM의 1%로 설정함'),
        ('확장계수(EF)', mus['ef'], '통계표'),
        ('산식', 'n = 모집단금액 × RF ÷ (TM − EM × EF)', ''),
        ('계산', f"{mus['bv']:,.0f} × {mus['rf']} ÷ ({mus['tm']:,.0f} − {mus['em']:,.0f} × {mus['ef']})",
         f"= {mus['bv'] * mus['rf'] / (mus['tm'] - mus['em'] * mus['ef']):,.2f} → 올림"),
        ('샘플크기', n, '건 (개별유의 전수 건수는 별도)'),
        ('', '', ''),
        ('[MUS 통계표 — 신뢰계수는 왜곡표시 0건 기준, 예상왜곡표시는 EM×EF로 반영]', '', ''),
        ('신뢰수준', '신뢰계수(RF)', '확장계수(EF)'),
    ]
    for level, (rf, ef) in sorted(_MUS_FACTORS.items()):
        rows.append((f'{level:.0%}' + (' ◀ 적용' if level == lv else ''), rf, ef))
    rows.append(('표의 근거', 'AICPA 감사샘플링 가이드(Audit Guide: Audit Sampling)',
                 'MUS 샘플크기 산식 및 신뢰계수(왜곡표시 0건)·확장계수 표'))
    return pd.DataFrame(rows, columns=['항목', '값', '비고'])


def _sampling_select(pop: pd.DataFrame, n: int, method: str, rng) -> tuple:
    """pop(정렬된 모집단, '_amt' 포함)에서 n건 추출. (선정 index 리스트, 사유 dict, 조건 dict)."""
    if n <= 0 or pop.empty:
        return [], {}, {}
    if n >= len(pop):
        return list(pop.index), {i: f'{method}(모집단 전체)' for i in pop.index}, {}

    if method == '금액상위':
        idx = pop.nlargest(n, '_amt').index.tolist()
        return idx, {i: '금액상위' for i in idx}, {}

    if method == '무작위':
        idx = pop.sample(n=n, random_state=_SAMPLING_SEED).index.tolist()
        return idx, {i: '무작위' for i in idx}, {}

    if method == '체계적':
        step = len(pop) / n
        start = rng.uniform(0, step)
        pos = [int(start + k * step) for k in range(n)]
        idx = [pop.index[p] for p in pos]
        return idx, {i: f'체계적({p + 1}번째)' for i, p in zip(idx, pos)}, {
            '추출간격': f'{step:,.2f}건', '시작점': f'{start + 1:,.2f}번째'}

    # MUS: 금액 누적이 (시작점 + k×구간)을 넘는 줄을 선택. 구간보다 큰 줄은 여러 번 걸려도 1건
    total = pop['_amt'].sum()
    interval = total / n
    start = rng.uniform(0, interval)
    cum = pop['_amt'].cumsum().to_numpy()
    hits = start + interval * np.arange(n)
    pos = pd.Series(cum).searchsorted(hits)          # 누적금액 >= 선택지점인 첫 줄
    idx, reasons = [], {}
    for h, p in zip(hits, pos):
        i = pop.index[min(p, len(pop) - 1)]
        if i in reasons:
            continue
        idx.append(i)
        big = '·구간초과' if pop.at[i, '_amt'] >= interval else ''
        reasons[i] = f'MUS(선택지점 {h:,.0f}{big})'
    # 구간보다 큰 줄은 선택지점 여러 개를 혼자 차지하므로 고유 줄 수 < 선택지점 수가 정상
    return idx, reasons, {'샘플구간': f'{interval:,.0f}원', '시작점': f'{start:,.0f}원',
                          '선택지점': f'{n}개 → 고유 줄 {len(idx)}건',
                          '구간초과 금액 줄': f"{int((pop['_amt'] >= interval).sum())}건"}


def analyze_audit_sampling(df: pd.DataFrame, params_list: list) -> dict:
    """15. 감사샘플링: 계정별 감사증빙 대조용 샘플(전표 줄 단위) 추출.

    표 구성
      샘플링조건       : 계정 1행 = 모집단·대사·샘플크기 근거·추출방법 조건 요약
      {계정명}_{차/대/양}: 샘플 목록 + 증빙 확인란(빈칸)
    AI로 보내지 않으므로 거래처명·적요는 실명 그대로 출력.
    """
    rows = [p for p in params_list if _nv(p.get('계정과목', ''))]
    if not rows:
        return {'샘플링조건': pd.DataFrame({'안내': [
            '15_감사샘플링 시트에 계정과목을 적고 실행여부를 Y로 두세요.']})}

    key_col = COL_JOURNAL_KEY if COL_JOURNAL_KEY in df.columns else COL_JOURNAL_ID
    dates = pd.to_datetime(df[COL_DATE], errors='coerce')
    cond_rows, out, fmt = [], {}, {}
    dir_tag = {'차변': '차', '대변': '대', 'both': '양'}
    COST_COL = '비용구분'
    has_cost_col = COST_COL in df.columns
    _cost_order = {'판관': 0, '제조': 1}
    grouped = {}      # 비용구분 통합 시트명 -> [계정별 샘플표]
    side_tables = {}  # 시트명 -> [통계표사용 계정의 샘플크기 산정표]
    sample_seq = {}   # 계정과목 -> 마지막 샘플 일련번호 (고유샘플번호용)

    for p in rows:
        acct = _nv(p.get('계정과목', ''))
        method = _nv(p.get('샘플링방법', '')) or 'MUS'
        method = next((m for m in _SAMPLING_METHODS if m.upper() == method.upper()), method)
        side = _nv(p.get('금액타입', '')) or 'both'
        if side not in dir_tag:
            side = 'both'
        start, end = _sampling_param_date(p.get('시작일')), _sampling_param_date(p.get('종료일'))
        cond = {'계정과목': acct, '샘플링방법': method, '금액타입': side,
                '기간': f"{start:%Y-%m-%d}" if start else '전체'}
        cond['기간'] += f" ~ {end:%Y-%m-%d}" if end else (' ~' if start else '')
        if method not in _SAMPLING_METHODS:
            cond_rows.append({**cond, '비고': f"샘플링방법 오류 — {'/'.join(_SAMPLING_METHODS)} 중 선택"})
            continue

        acct_mask = _account_match_flexible(df[COL_ACCOUNT], acct)
        if start is not None:
            acct_mask &= dates >= start
        if end is not None:
            acct_mask &= dates <= end
        # 비용구분(선택, samdong 등 원장에 '비용구분'(판관/제조) 컬럼이 있는 회사 전용):
        # Y 지정 시 같은 계정을 비용구분별 모집단으로 나눠 각각 샘플크기만큼 추출
        # (2026-11-05 blue sky 결정 — 구분별 모집단이 다르므로 합계 배분 대신 각각 추출).
        # 값에 '판관'·'제조'(콤마로 복수 가능)를 적으면 그 구분만 모집단으로 추출
        # (2026-11-05 blue sky 요청). Y = 원장에 있는 구분 전부 각각.
        cost_key = next((k for k in p.keys() if '비용구분' in str(k)), None)
        cost_raw = _nv(str(p.get(cost_key, ''))).strip() if cost_key else ''
        split_cost = has_cost_col and cost_raw.upper() in ('Y', 'O', 'TRUE')
        groups = [(None, pd.Series(True, index=df.index))]
        if cost_raw and not has_cost_col:
            # 원장에 비용구분 컬럼이 없고 계정명 자체로 판관/제조가 갈리는 회사
            # (samdong_material: '복리후생비(제)'·'운반비(판)'): task_list 비용구분 값은
            # 모집단 필터 없이 통합 시트(판관비/제조경비) 배치 기준으로만 쓴다
            # (2026-11-06 blue sky 요청).
            if cost_raw in _COST_SHEET_NAMES:
                groups = [(cost_raw, pd.Series(True, index=df.index))]
        elif cost_raw and not split_cost:
            cv = df[COST_COL].fillna('').astype(str).str.strip()
            picks = [v.strip() for v in re.split(r'[,/\n]', cost_raw) if v.strip()]
            # '매출'은 원장 비용구분 값(판관/제조)이 비어 있는 계정이므로 거르지 않고 배치만
            groups = [(v, pd.Series(True, index=df.index) if v in _COST_GROUP_ONLY else cv == v)
                      for v in picks]
        if split_cost:
            cv = df[COST_COL].fillna('').astype(str).str.strip()
            vals = [v for v in pd.unique(cv[acct_mask]) if v]
            vals.sort(key=lambda v: (_cost_order.get(v, 2), v))
            if vals:
                groups = [(v, cv == v) for v in vals]
                if (acct_mask & (cv == '')).any():
                    groups.append(('미지정', cv == ''))
        cond0 = cond
        for cost_val, grp_mask in groups:
            lines = df[acct_mask & grp_mask].copy()
            dr, cr = lines[COL_DEBIT].fillna(0), lines[COL_CREDIT].fillna(0)
            if side == '차변':
                lines['_amt'] = dr.abs()
            elif side == '대변':
                lines['_amt'] = cr.abs()
            else:
                lines['_amt'] = dr.abs() + cr.abs()
            # (-)금액 줄(역분개·취소 등)은 증빙 대조 샘플로 채택하지 않음 → 모집단에서 제외
            # (2026-11-13 blue sky 요청). 대사는 원장합계 = 모집단 + (-)제외로 맞춤.
            if side == '차변':
                neg = dr < 0
            elif side == '대변':
                neg = cr < 0
            else:
                neg = (dr < 0) | (cr < 0)
            pop = lines[(lines['_amt'] > 0) & ~neg].copy()
            pop['_date'] = dates[pop.index]
            sort_cols = ['_date'] + ([COL_JOURNAL_ID] if COL_JOURNAL_ID in pop.columns else [])
            pop = pop.sort_values(sort_cols, kind='stable')

            # 모집단 대사: 원장(분개장) 해당 계정·기간·방향 합계 vs 모집단 합계
            ledger_total = float(lines['_amt'].sum())
            pop_total = float(pop['_amt'].sum())
            cond = dict(cond0)
            if cost_val is not None:
                cond['비용구분'] = cost_val
            neg_n, neg_total = int(neg.sum()), float(lines.loc[neg, '_amt'].sum())
            cond.update({'모집단건수': len(pop), '모집단금액': pop_total,
                         '(-)제외건수': neg_n, '(-)제외금액': -neg_total,
                         '대사(원장합계)': ledger_total,
                         '대사차이': round(ledger_total - pop_total - neg_total, 2)})
            if pop.empty:
                cond_rows.append({**cond, '비고': '모집단 없음 (계정명·기간·금액타입 확인)'})
                continue

            rng = np.random.default_rng(_SAMPLING_SEED)
            reasons = {}

            # ① 개별유의금액 이상 전수 (샘플크기와 별도)
            key_amt = _sampling_param_amount(p.get('개별유의금액'))
            if key_amt:
                for i in pop.index[pop['_amt'] >= key_amt]:
                    reasons[i] = f'개별유의금액 이상 전수({key_amt:,.0f}원↑)'
            key_n = len(reasons)
            rest = pop.drop(index=list(reasons))

            # ② 샘플크기 (통계표 사용 시 MUS 공식, 아니면 입력값)
            size_basis = ''
            mus_info = None
            n = int(_ai_param_num(p.get('샘플크기'), _SAMPLING_DEFAULT_SIZE))
            use_table = _nv(str(p.get('통계표사용', ''))).upper() in ('Y', 'O', 'TRUE')
            if use_table:
                conf = _ai_param_num(p.get('신뢰수준'), 0.95)
                conf = conf / 100 if conf > 1 else conf
                tm = _sampling_param_amount(p.get('허용왜곡표시'))
                em = _sampling_param_amount(p.get('예상왜곡표시')) or 0.0
                if not tm:
                    msg = ('샘플 미추출 — 통계표사용=Y인데 허용왜곡표시가 비어 있음 '
                           '(허용왜곡표시 금액을 넣거나, 입력한 샘플크기로 뽑으려면 통계표사용=N)')
                    cond_rows.append({**cond, '결과시트': '미추출', '비고': msg})
                    print(f'    [감사샘플링] {acct}: {msg}', flush=True)
                    continue
                try:
                    n, size_basis, mus_info = _sampling_mus_size(float(rest['_amt'].sum()), conf, tm, em)
                except ValueError as e:
                    cond_rows.append({**cond, '비고': str(e)})
                    continue
            else:
                size_basis = f'입력값 {n}건'

            # ③ 이상거래 우선 포함 (샘플크기에 포함): 최대값 + Z-score 3 이상(높은 순).
            #    금액 분포가 한쪽으로 긴 계정(외상매출금 등)은 Z≥3이 수백 건이라 샘플 전체를
            #    이상거래가 차지해 버림(2026-10-22 daesun 테스트) → 샘플크기의 20%까지만.
            anomaly_n = 0
            if _nv(str(p.get('이상거래포함', ''))).upper() in ('Y', 'O', 'TRUE') and not rest.empty:
                amt = rest['_amt']
                sd = amt.std(ddof=0)
                z = (amt - amt.mean()) / sd if sd > 0 else amt * 0
                picks = {amt.idxmax(): f'이상거래(최대값, Z={z[amt.idxmax()]:.1f})'}
                for i in z[z >= 3].sort_values(ascending=False).index:
                    picks.setdefault(i, f'이상거래(Z={z[i]:.1f})')
                cap = max(1, int(round(n * _SAMPLING_ANOMALY_CAP)))
                for i in list(picks)[:cap]:
                    reasons[i] = picks[i]
                anomaly_n = min(len(picks), cap)
                if len(picks) > cap:
                    cond['이상거래 후보'] = f'{len(picks)}건 중 상위 {cap}건 포함'
                rest = rest.drop(index=[i for i in rest.index if i in reasons])

            # ④ 나머지를 선택한 방법으로 추출
            idx, why, extra = _sampling_select(rest, n - anomaly_n, method, rng)
            reasons.update(why)

            sample = pop.loc[[i for i in pop.index if i in reasons]].copy()
            sample['선정사유'] = [reasons[i] for i in sample.index]
            if key_col in df.columns:
                keys = set(sample[key_col].dropna())
                others = df[df[key_col].isin(keys) & ~_account_match_flexible(df[COL_ACCOUNT], acct)]
                per_key = (others.groupby(key_col)[COL_ACCOUNT]
                           .agg(lambda s: ','.join(pd.unique(s.astype(str)))).to_dict())
                sample['상대계정'] = sample[key_col].map(per_key).fillna('')
            else:
                sample['상대계정'] = ''

            # 고유샘플번호 = 계정과목-일련번호(예: 해외제품매출액-01) (2026-11-13 blue sky 요청).
            # 같은 계정을 비용구분·방향·방법별로 여러 번 뽑아도 겹치지 않게 번호를 이어서 매김.
            seq0 = sample_seq.get(acct, 0)
            sample_seq[acct] = seq0 + len(sample)
            tbl = pd.DataFrame({
                'No': range(1, len(sample) + 1),
                '샘플번호': [f'{acct}-{k:02d}' for k in range(seq0 + 1, seq0 + len(sample) + 1)],
                '전표일자': sample['_date'].dt.strftime('%Y-%m-%d').values,
                '전표번호': sample[COL_JOURNAL_ID].values if COL_JOURNAL_ID in sample.columns else '',
                '계정명': sample[COL_ACCOUNT].values,
                '거래처명': sample[COL_CLIENT].values if COL_CLIENT in sample.columns else '',
                '적요': sample[COL_DESC].values if COL_DESC in sample.columns else '',
                '차변': sample[COL_DEBIT].values, '대변': sample[COL_CREDIT].values,
                '샘플금액': sample['_amt'].values,
                '상대계정': sample['상대계정'].values,
                '선정사유': sample['선정사유'].values,
            })
            # 비용구분 열: 분리(Y) 여부와 관계없이 원장에 비용구분 값이 있는 계정이면 항상 표시
            # (2026-11-05 blue sky 요청 — 시트명은 그대로, 제조/판관만 보이게). 매출·원재료처럼
            # 값이 전부 비어 있는 계정은 열을 넣지 않는다.
            if has_cost_col:
                cvals = sample[COST_COL].fillna('').astype(str).str.strip()
                if cost_val is not None or (cvals != '').any():
                    tbl.insert(5, '비용구분', cvals.values)
            elif cost_val is not None:
                tbl.insert(5, '비용구분', cost_val)
            for c in _EVIDENCE_COLS:
                tbl[c] = ''

            if cost_val is not None:
                # 비용구분을 지정한 계정은 계정별 시트 대신 구분별 통합 시트(판관비/제조경비)에
                # 모아 담는다 (2026-11-05 blue sky 요청). 시트 위치는 처음 나온 자리.
                sname = _safe_sheet(_COST_SHEET_NAMES.get(cost_val, cost_val))
                grouped.setdefault(sname, [])
                out.setdefault(sname, None)
                grouped[sname].append(tbl)
            else:
                sname = _safe_sheet(f'{acct}_{dir_tag[side]}')
                while sname in out:      # 같은 계정·방향을 방법만 달리 여러 줄 적은 경우
                    sname = _safe_sheet(f'{acct}_{dir_tag[side]}_{method}')
                    if sname in out:
                        sname = _safe_sheet(f'{sname}{len(out)}')
                out[sname] = tbl
            fmt[sname] = {'차변': '#,##0', '대변': '#,##0', '샘플금액': '#,##0'}
            if mus_info:
                label = f'{acct}({cost_val})' if cost_val else acct
                side_tables.setdefault(sname, []).append(
                    _sampling_stat_table(f'{label} / {side} / {method}', key_n, key_amt, mus_info, n))

            sample_total = float(sample['_amt'].sum())
            cond.update({
                '샘플크기 근거': size_basis,
                '개별유의 전수': key_n, '이상거래': anomaly_n, '방법추출': len(idx),
                '샘플합계건수': len(sample), '샘플금액': sample_total,
                '금액커버리지': f'{sample_total / pop_total:.1%}' if pop_total else '-',
                '추출조건': ', '.join(f'{k} {v}' for k, v in extra.items()),
                '시드': _SAMPLING_SEED, '결과시트': sname,
                '비고': '' if len(idx) + anomaly_n >= min(n, len(pop) - key_n) else '모집단이 샘플크기보다 작아 전체 추출',
            })
            cond_rows.append(cond)
            print(f'    [감사샘플링] {acct}{"(" + cost_val + ")" if cost_val else ""}({side}, {method}) 모집단 {len(pop):,}건 → 샘플 {len(sample)}건 '
                  f'(전수 {key_n}·이상 {anomaly_n}·{method} {len(idx)})', flush=True)

    if grouped:
        # 통합 시트는 처음 나온 자리에 매출 → 판관비 → 제조경비 → 그 외 순으로 배치
        order = {name: i for i, name in enumerate(_COST_SHEET_NAMES.values())}
        gnames = sorted(grouped, key=lambda n: (order.get(n, len(order)), n))
        first = next(i for i, k in enumerate(out) if k in grouped)
        keys = [k for k in out if k not in grouped]
        keys[first:first] = gnames
        merged_out = {}
        for k in keys:
            if k in grouped:
                merged = pd.concat(grouped[k], ignore_index=True)
                merged['No'] = range(1, len(merged) + 1)
                merged_out[k] = merged
            else:
                merged_out[k] = out[k]
        out = merged_out

    result = {'샘플링조건': pd.DataFrame(cond_rows)}
    result.update(out)
    fmt['샘플링조건'] = {c: '#,##0' for c in ('모집단건수', '모집단금액', '(-)제외건수', '(-)제외금액',
                                              '대사(원장합계)', '대사차이',
                                              '개별유의 전수', '이상거래', '방법추출', '샘플합계건수', '샘플금액')}
    result['_number_format_cols'] = fmt
    if side_tables:
        result['_side_tables'] = side_tables
    return result


# ── 26. AI 계정별 분석 실행 (Gemini 구조화 응답) ───────────────────────────────
# 2026-10-22 개편: 금액상위 10%(최대 30건) 단순 샘플 → 스마트샘플링(샘플링비율·구성비를
# task_list 26번 시트에서 계정별 지정) + 분석 항목을 계정요약/거래특징/경영자주장별
# 위험요소/감사인 제언으로 구체화 (blue sky 제공 '총계정원장_AI분석_1_보통예금' 양식 기준).
# '결과'·'확인전표' 표는 data_injector AI_INJECT 호환을 위해 기존 컬럼을 그대로 유지하고,
# 상세 내용은 '분석보고서'·'위험요소'·'샘플' 표로 따로 낸다.

# 파라미터 시트에서 비워두면 쓰는 기본값 (비율은 0.05 / 5 / 5% 어느 형식으로 적어도 됨)
_AI_SAMPLE_DEFAULTS = {'샘플링비율': 0.05, '최소건수': 30, '최대건수': 150}
_AI_SAMPLE_MIX = {'금액상위': 0.30, '최신': 0.20, '이상치': 0.10, '월별': 0.30, '랜덤': 0.10}
_AI_RANDOM_SEED = 42   # 재실행해도 같은 표본이 나오도록 고정

_AI_ASSERTIONS = ['발생', '완전성', '정확성·분류', '권한·승인', '기간귀속(Cut-off)', '실질(Substance)']

_AI_REVIEW_SCHEMA = {
    'type': 'OBJECT',
    'properties': {
        '계정성격':     {'type': 'STRING', 'description': '계정의 성격과 목적, 회사 내 역할'},
        '거래규모':     {'type': 'STRING', 'description': '총 거래액·차변/대변 합계·순증감을 숫자로 명시'},
        '거래패턴':     {'type': 'STRING', 'description': '월별 추이·집중 시기·반복 거래 유형'},
        '전기대비증감': {'type': 'STRING', 'description': '전기 동기간 대비 증감과 원인 추정. 전기 자료가 없으면 그 사실을 기재'},
        '주요거래처':   {'type': 'STRING', 'description': '금액 기준 주요 거래처(가명)와 비중, 상대계정 구성'},
        '금액분포':     {'type': 'STRING', 'description': '중앙값·평균·최대값 등 분포 특징과 이상치'},
        '거래주기':     {'type': 'STRING', 'description': '정기/비정기 거래, 결산기 집중 여부'},
        '위험요소': {
            'type': 'ARRAY',
            'description': '경영자 주장별 위험 평가. 데이터로 근거를 댈 수 있는 주장만 작성',
            'items': {
                'type': 'OBJECT',
                'properties': {
                    '경영자주장':   {'type': 'STRING', 'enum': _AI_ASSERTIONS},
                    '위험수준':     {'type': 'STRING', 'enum': ['높음', '중간', '낮음']},
                    '주요사례':     {'type': 'STRING', 'description': '일자·금액·거래처(가명)를 포함한 구체적 거래 사례'},
                    '평가근거':     {'type': 'STRING'},
                    '제안감사절차': {'type': 'STRING', 'description': '확인할 증빙·문서와 수행할 절차를 구체적으로'},
                    '관련전표번호': {'type': 'ARRAY', 'items': {'type': 'STRING'},
                                     'description': '제공된 샘플의 전표번호만 인용(임의 생성 금지), 없으면 []'},
                },
                'required': ['경영자주장', '위험수준', '주요사례', '평가근거', '제안감사절차'],
            },
        },
        '감사인제언':   {'type': 'ARRAY', 'items': {'type': 'STRING'},
                         'description': '추가 감사절차·내부통제 개선 제언 (3개 내외)'},
        '위험평가':     {'type': 'STRING', 'enum': ['높음', '중간', '낮음']},
        '주요특이사항': {'type': 'STRING'},
        '결론':        {'type': 'STRING', 'enum': ['적정', '추가확인필요', '부적정']},
        '결론근거':     {'type': 'STRING'},
        '추가확인사항': {'type': 'STRING'},
        '확인필요전표': {
            'type': 'ARRAY',
            'description': (
                '결론근거·추가확인사항의 근거가 되는 개별 전표. 반드시 프롬프트에 '
                '제공된 샘플 거래의 전표번호만 인용할 것(임의 생성 금지). '
                '확인할 특정 전표가 없으면 빈 배열([])로 둘 것.'
            ),
            'items': {
                'type': 'OBJECT',
                'properties': {
                    '전표번호': {'type': 'STRING', 'description': '제공된 샘플 데이터의 전표번호를 그대로 인용'},
                    '확인사유': {'type': 'STRING'},
                },
                'required': ['전표번호', '확인사유'],
            },
        },
    },
    'required': ['계정성격', '거래규모', '거래패턴', '전기대비증감', '주요거래처', '금액분포',
                 '거래주기', '위험요소', '감사인제언', '위험평가', '주요특이사항', '결론', '결론근거'],
}


def _get_gemini_client_and_config():
    """GEMINI_API_KEY(.env)로 genai.Client 생성 + 구조화 출력용 config 반환.

    google-generativeai(구 SDK)는 지원 종료되어 신규 google-genai SDK 사용.
    """
    from google import genai
    from google.genai import types

    api_key = os.environ.get('GEMINI_API_KEY', '').strip()
    if not api_key:
        raise RuntimeError(
            "GEMINI_API_KEY가 설정되어 있지 않습니다. 프로젝트 루트 .env 파일에 "
            "GEMINI_API_KEY=발급받은키 형식으로 추가한 뒤 다시 실행하세요."
        )
    # 2.5 계열은 신규 API 키에 404(no longer available to new users)로 막히는 사례 확인됨
    # (2026-08 기준) → '-latest' 별칭 기본값으로 향후 모델 교체에도 안전하게 대응
    model_name = os.environ.get('GEMINI_MODEL', 'gemini-flash-lite-latest').strip()
    client = genai.Client(api_key=api_key)
    config = types.GenerateContentConfig(
        response_mime_type='application/json',
        response_schema=_AI_REVIEW_SCHEMA,
    )
    return client, model_name, config


def _ai_param_num(v, default):
    """파라미터 셀 값 → float. 비었거나 숫자가 아니면 default."""
    try:
        f = float(str(v).replace('%', '').replace(',', '').strip())
    except (TypeError, ValueError):
        return default
    return default if pd.isna(f) else f


def _ai_sampling_config(p: dict) -> dict:
    """26번 파라미터 행 1개에서 샘플링 설정을 읽는다. 빈 칸은 기본값."""
    def _ratio(v, default):
        f = _ai_param_num(v, default)
        return f / 100 if f > 1 else f      # 5 또는 5% 로 적어도 0.05 로 해석

    cfg = {
        '샘플링비율': _ratio(p.get('샘플링비율'), _AI_SAMPLE_DEFAULTS['샘플링비율']),
        '최소건수': int(_ai_param_num(p.get('최소건수'), _AI_SAMPLE_DEFAULTS['최소건수'])),
        '최대건수': int(_ai_param_num(p.get('최대건수'), _AI_SAMPLE_DEFAULTS['최대건수'])),
    }
    mix = {k: max(_ratio(p.get(k), d), 0.0) for k, d in _AI_SAMPLE_MIX.items()}
    total = sum(mix.values())
    cfg['구성'] = ({k: v / total for k, v in mix.items()} if total > 0 else dict(_AI_SAMPLE_MIX))
    cfg['중점검토사항'] = _nv(p.get('중점검토사항', ''))
    return cfg


def _ai_anomaly_flags(sub: pd.DataFrame) -> pd.Series:
    """행별 이상징후 사유 문자열('주말,라운드금액' 등). 해당 없으면 ''."""
    flags = pd.Series('', index=sub.index)

    def _add(mask, label):
        flags.loc[mask] = flags.loc[mask] + (label + ',')

    _add(sub['_date'].dt.dayofweek >= 5, '주말전기')
    amt = sub['_amt']
    q1, q3 = amt.quantile(0.25), amt.quantile(0.75)
    if q3 > q1:
        _add(amt > q3 + 3 * (q3 - q1), '금액이상치(IQR)')
    _add((amt >= 1_000_000) & (amt % 1_000_000 == 0), '라운드금액')
    if COL_CLIENT in sub.columns:
        cli = sub[COL_CLIENT].fillna('').astype(str).str.strip()
        once = cli.map(cli.value_counts()) == 1
        _add(once & (cli != ''), '1회성거래처')
    if COL_DESC in sub.columns:
        _add(sub[COL_DESC].fillna('').astype(str).str.strip() == '', '적요미기재')
    return flags.str.rstrip(',')


def _ai_smart_sample(sub: pd.DataFrame, cfg: dict):
    """스마트샘플링. (샘플 DataFrame['샘플선정사유' 포함], 목표 샘플크기) 반환.

    구성비 순서(금액상위→최신→이상치→월별→랜덤)대로 뽑고, 앞 단계에서 이미 뽑힌 행은
    다시 뽑지 않는다. 어떤 단계에서 후보가 모자라 못 채운 건수는 다음 단계로 넘긴다.
    """
    n_total = len(sub)
    n = int(round(n_total * cfg['샘플링비율']))
    n = max(cfg['최소건수'], min(cfg['최대건수'], n))
    n = min(n, n_total)

    alloc = {k: int(round(n * r)) for k, r in cfg['구성'].items()}
    alloc['랜덤'] += n - sum(alloc.values())        # 반올림 오차는 랜덤에서 흡수

    picked, reasons = [], {}
    remain = sub.copy()
    carry = 0
    for key in ('금액상위', '최신', '이상치', '월별', '랜덤'):
        quota = alloc[key] + carry
        if quota <= 0 or remain.empty:
            carry = max(quota, 0)
            continue
        if key == '금액상위':
            idx = remain.nlargest(quota, '_amt').index.tolist()
        elif key == '최신':
            idx = remain.sort_values(['_date', '_amt'], ascending=False).head(quota).index.tolist()
        elif key == '이상치':
            cand = remain[remain['_flag'] != '']
            idx = cand.nlargest(quota, '_amt').index.tolist()
        elif key == '월별':
            # 월마다 금액 큰 순으로 한 건씩 돌아가며 뽑아 전 기간을 고르게 덮음
            by_month = [g.sort_values('_amt', ascending=False).index.tolist()
                        for _, g in remain.groupby('_ym')]
            idx, r = [], 0
            while len(idx) < quota and any(r < len(m) for m in by_month):
                idx += [m[r] for m in by_month if r < len(m)][:quota - len(idx)]
                r += 1
        else:
            idx = remain.sample(n=min(quota, len(remain)),
                                random_state=_AI_RANDOM_SEED).index.tolist()
        for i in idx:
            picked.append(i)
            reasons[i] = key if key != '이상치' else f"이상치({remain.at[i, '_flag']})"
        remain = remain.drop(index=idx)
        carry = quota - len(idx)

    sample = sub.loc[picked].copy()
    sample['샘플선정사유'] = [reasons[i] for i in picked]
    return sample.sort_values('_date'), n


def _ai_counter_accounts(df: pd.DataFrame, acct_mask: pd.Series) -> tuple:
    """(전표그룹키→상대계정 문자열 dict, 상대계정 금액 Top10 DataFrame)."""
    key_col = COL_JOURNAL_KEY if COL_JOURNAL_KEY in df.columns else COL_JOURNAL_ID
    if key_col not in df.columns:
        return {}, pd.DataFrame()
    keys = df.loc[acct_mask, key_col].dropna().unique()
    others = df[df[key_col].isin(keys) & ~acct_mask]
    if others.empty:
        return {}, pd.DataFrame()
    per_key = (others.groupby(key_col)[COL_ACCOUNT]
               .agg(lambda s: ','.join(pd.unique(s.astype(str))[:3])).to_dict())
    amt = others[COL_DEBIT].fillna(0) + others[COL_CREDIT].fillna(0)
    top = (others.assign(_a=amt).groupby(COL_ACCOUNT)['_a'].agg(['sum', 'count'])
           .sort_values('sum', ascending=False).head(10).reset_index())
    top.columns = ['상대계정', '금액합계', '건수']
    return per_key, top


# 적요 속 실명 익명화 (2026-10-22): 거래처명 컬럼만 가명 처리하면 적요에 같은 이름이
# 그대로 남아 AI로 전송됐다(daesun 51%, samdong 24% 라인). 분개장 전체 거래처명을
# 가명으로 치환하고, '홍길동 차장'처럼 직함 앞 이름도 가린다.
_AI_NAME_STOPWORDS = {'기타', '개인', '현금', '미지정', '없음', '해당없음', '일반', '본사', '지점'}
_AI_CORP_TOKENS_RE = re.compile(r'\(주\)|㈜|주식회사|\(유\)|유한회사|\(재\)|재단법인|\(사\)|사단법인')
_AI_PERSON_TITLE_RE = re.compile(
    r'(?<![가-힣])[가-힣]{2,4}(?=\s?(?:대표이사|대표|회장|사장|부사장|전무|상무|이사|본부장|'
    r'실장|팀장|부장|차장|과장|대리|주임|사원|선생님|교수|님)(?![가-힣]))')


def _ai_client_name_regex(df: pd.DataFrame):
    """분개장 전체 거래처명(+법인격 표기 뺀 이름) → 가명 치환용 (regex, {변형: 가명})."""
    if COL_CLIENT not in df.columns:
        return None, {}
    variants = {}
    for name in df[COL_CLIENT].dropna().astype(str).str.strip().unique():
        if len(name) < 2 or name in _AI_NAME_STOPWORDS:
            continue
        alias = get_safe_client_name(name)
        core = _AI_CORP_TOKENS_RE.sub('', name).strip()
        for v in (name, core):
            if len(v) >= 2 and v not in _AI_NAME_STOPWORDS:
                variants.setdefault(v, alias)
    if not variants:
        return None, {}
    pattern = re.compile('|'.join(re.escape(v) for v in sorted(variants, key=len, reverse=True)))
    return pattern, variants


def _ai_anonymize_text(text, name_re, variants) -> str:
    """AI 전송용 적요: 거래처 실명→가명, 직함 앞 사람이름→○○○, 계좌·전화번호 마스킹."""
    if text is None or (isinstance(text, float) and pd.isna(text)):
        return ''
    s = str(text)
    if name_re is not None:
        s = name_re.sub(lambda m: variants[m.group()], s)
    s = _AI_PERSON_TITLE_RE.sub('○○○', s)
    return mask_sensitive_info(s)


def _ai_period_summary(sub: pd.DataFrame) -> dict:
    return {
        '건수': len(sub),
        '차변합계': float(sub[COL_DEBIT].sum()), '차변건수': int((sub[COL_DEBIT] != 0).sum()),
        '대변합계': float(sub[COL_CREDIT].sum()), '대변건수': int((sub[COL_CREDIT] != 0).sum()),
        '순증감(차-대)': float(sub[COL_DEBIT].sum() - sub[COL_CREDIT].sum()),
    }


def _ai_build_material(df: pd.DataFrame, acct: str, cfg: dict, name_re=None, variants=None):
    """계정 1개의 AI 입력 자료. 대상 없으면 None.
    name_re/variants는 _ai_client_name_regex() 결과(적요 속 거래처 실명 치환용).

    df에 '구분'(당기/전기)이 있으면 당기에서만 샘플을 뽑고 전기는 비교 통계로만 쓴다
    (분석목록 26번 분석대상을 '전체'로 두어야 전기 비교가 들어감).
    """
    acct_mask = _account_match_flexible(df[COL_ACCOUNT], acct)
    if not acct_mask.any():
        return None
    gc = _get_gubun_col(df)
    is_cur = (df[gc].astype(str).str.strip() == '당기') if gc else pd.Series(True, index=df.index)
    # 당기 표시가 없는 데이터면 전체를 당기로 — 데이터 전체 기준으로 판단해야 함.
    # 계정 기준으로 판단하면 당기에 없는 계정이 전기 행(예: data/previous의 시산표 행,
    # 전표일자 없음)을 당기로 끌어와 기간 표시에서 NaT strftime 오류가 남 (2026-10-27 daesun 이자비용)
    if gc and not is_cur.any():
        is_cur = pd.Series(True, index=df.index)
    cur = df[acct_mask & is_cur].copy()
    prev = df[acct_mask & ~is_cur].copy() if gc else pd.DataFrame()

    cur['_date'] = pd.to_datetime(cur[COL_DATE], errors='coerce')
    cur = cur[cur['_date'].notna()]
    if cur.empty:
        print(f'    [AI검토] {acct} → 당기 거래(전표일자 있는 행) 없음 — 건너뜀', flush=True)
        return None
    cur['_ym'] = cur['_date'].dt.strftime('%Y-%m')
    cur['_amt'] = cur[[COL_DEBIT, COL_CREDIT]].abs().max(axis=1)
    cur['_flag'] = _ai_anomaly_flags(cur)

    sample, target_n = _ai_smart_sample(cur, cfg)
    per_key, counter_top = _ai_counter_accounts(df[is_cur], acct_mask[is_cur])
    key_col = COL_JOURNAL_KEY if COL_JOURNAL_KEY in sample.columns else COL_JOURNAL_ID
    sample['상대계정'] = sample[key_col].map(per_key).fillna('') if key_col in sample.columns else ''

    # 건수는 금액이 0이 아닌 라인만 (count()는 0원 라인까지 세어 차변건수=대변건수가 돼버림)
    monthly = cur.groupby('_ym').agg(
        차변합계=(COL_DEBIT, 'sum'), 차변건수=(COL_DEBIT, lambda s: int((s != 0).sum())),
        대변합계=(COL_CREDIT, 'sum'), 대변건수=(COL_CREDIT, lambda s: int((s != 0).sum())),
    ).reset_index().rename(columns={'_ym': 'YM'})

    clients = pd.DataFrame()
    if COL_CLIENT in cur.columns:
        clients = (cur.assign(_c=cur[COL_CLIENT].apply(get_safe_client_name))
                   .groupby('_c')['_amt'].agg(['sum', 'count'])
                   .sort_values('sum', ascending=False).head(10).reset_index())
        clients.columns = ['거래처(가명)', '금액합계', '건수']
    descs = pd.DataFrame()
    if COL_DESC in cur.columns:
        # 고유 적요별로 먼저 세고 익명화한 뒤 다시 합산 (행마다 정규식 치환하지 않도록)
        vc = cur[COL_DESC].fillna('').astype(str).str.strip().replace('', '(미기재)').value_counts()
        vc.index = [_ai_anonymize_text(t, name_re, variants) for t in vc.index]
        descs = (vc.groupby(level=0).sum().sort_values(ascending=False).head(10)
                 .rename_axis('적요').reset_index(name='건수'))

    nz = cur.loc[cur['_amt'] > 0, '_amt']
    dist = nz.describe(percentiles=[0.25, 0.5, 0.75]) if not nz.empty else pd.Series(dtype=float)
    flag_counts = (cur['_flag'].str.split(',').explode().replace('', pd.NA).dropna()
                   .value_counts().to_dict())

    return {
        'cur': cur, 'sample': sample, 'target_n': target_n,
        'summary': _ai_period_summary(cur),
        'prev_summary': _ai_period_summary(prev) if not prev.empty else None,
        'period': (cur['_date'].min(), cur['_date'].max()),
        'monthly': monthly, 'clients': clients, 'counter_top': counter_top,
        'descs': descs, 'dist': dist, 'flag_counts': flag_counts,
        'name_re': name_re, 'variants': variants,
    }


def _ai_sample_for_prompt(m: dict) -> pd.DataFrame:
    """AI 전송용 샘플 — 거래처 가명·적요 익명화(실명·직함 앞 이름·계좌번호), 필요한 컬럼만."""
    sample = m['sample']
    s = pd.DataFrame({
        '전표일자': sample['_date'].dt.strftime('%Y-%m-%d'),
        '전표번호': sample[COL_JOURNAL_ID].astype(str) if COL_JOURNAL_ID in sample.columns else '',
        '거래처': sample[COL_CLIENT].apply(get_safe_client_name) if COL_CLIENT in sample.columns else '',
        '적요': (sample[COL_DESC].apply(lambda t: _ai_anonymize_text(t, m['name_re'], m['variants']))
                 if COL_DESC in sample.columns else ''),
        '차변': sample[COL_DEBIT], '대변': sample[COL_CREDIT],
        '상대계정': sample['상대계정'], '선정사유': sample['샘플선정사유'],
    })
    return s


def _build_ai_review_prompt(company_name: str, acct: str, m: dict, cfg: dict) -> str:
    def _won(v):
        return f'{v:,.0f}원'

    s, p = m['summary'], m['prev_summary']
    d = m['dist']
    mix_txt = ', '.join(f'{k} {v:.0%}' for k, v in cfg['구성'].items())
    prev_txt = ('전기 자료 없음 (전기 비교 불가)' if p is None else
                f"전기 동기간: 건수 {p['건수']:,}건, 차변 {_won(p['차변합계'])}({p['차변건수']:,}건), "
                f"대변 {_won(p['대변합계'])}({p['대변건수']:,}건), 순증감 {_won(p['순증감(차-대)'])}")
    dist_txt = ('-' if d.empty else
                f"최소 {_won(d['min'])} / 25% {_won(d['25%'])} / 중앙값 {_won(d['50%'])} / "
                f"75% {_won(d['75%'])} / 최대 {_won(d['max'])} / 평균 {_won(d['mean'])}")
    flags_txt = ', '.join(f'{k} {v:,}건' for k, v in m['flag_counts'].items()) or '없음'
    focus_txt = (f"\n[감사인 중점검토사항]\n{cfg['중점검토사항']}\n"
                 f"위 사항을 위험요소 평가와 결론에 반드시 반영하세요.\n" if cfg['중점검토사항'] else '')

    return f"""당신은 한국 외부감사인(공인회계사)입니다. 아래는 '{company_name}'의 '{acct}' 계정 분개장
데이터 분석 자료입니다. 위험기반 감사접근법(Risk-based Approach)에 따라 분석하세요.
거래처명은 가명(Client_###), 적요의 계좌번호 등 민감정보는 마스킹되어 있습니다.

[분석 기간·규모]
기간: {m['period'][0]:%Y-%m-%d} ~ {m['period'][1]:%Y-%m-%d}
당기: 건수 {s['건수']:,}건, 차변 {_won(s['차변합계'])}({s['차변건수']:,}건), 대변 {_won(s['대변합계'])}({s['대변건수']:,}건), 순증감 {_won(s['순증감(차-대)'])}
{prev_txt}

[금액 분포 (라인별 금액)]
{dist_txt}

[월별 차변/대변 합계·건수]
{m['monthly'].to_csv(index=False)}
[금액 기준 주요 거래처 Top10]
{m['clients'].to_csv(index=False) if not m['clients'].empty else '-'}
[상대계정 Top10 (같은 전표의 다른 계정)]
{m['counter_top'].to_csv(index=False) if not m['counter_top'].empty else '-'}
[빈출 적요 Top10]
{m['descs'].to_csv(index=False) if not m['descs'].empty else '-'}
[이상징후 집계 (전체 거래 기준)]
{flags_txt}

[스마트샘플 {len(m['sample'])}건 — 전체 {s['건수']:,}건 중 샘플링비율 {cfg['샘플링비율']:.0%}(최소 {cfg['최소건수']}건·최대 {cfg['최대건수']}건), 구성: {mix_txt}]
{_ai_sample_for_prompt(m).to_csv(index=False)}{focus_txt}
[작성 지침 — JSON 스키마에 맞춰 한국어로 작성]
1. 계정요약: 계정성격(성격과 목적), 거래규모(총액·차대변·순증감을 억원 단위 숫자로), 거래패턴(월별 추이·집중 시기),
   전기대비증감(전기 동기간 대비 증감률과 원인 추정).
2. 거래특징: 주요거래처(상위 거래처·상대계정 구성과 비중), 금액분포(중앙값 대비 최대값 등 편중도),
   거래주기(정기/비정기, 결산월·분기말 집중 여부).
3. 위험요소: 경영자주장({', '.join(_AI_ASSERTIONS)}) 중 이 계정에 의미 있는 항목마다
   위험수준·주요사례(일자·금액·거래처 가명을 구체적으로)·평가근거·제안감사절차(확인할 증빙과 절차)를 작성하고,
   근거가 된 샘플 전표번호를 관련전표번호에 인용하세요. 자료로 근거를 댈 수 없는 주장은 넣지 마세요.
4. 감사인제언: 추가 감사절차·내부통제 개선 제언 3개 내외.
5. 종합: 위험평가, 주요특이사항, 결론, 결론근거, 추가확인사항, 확인필요전표.
전표번호는 반드시 위 샘플에 있는 것만 인용하고 임의로 만들어내지 마세요. 숫자는 위 자료에서 계산 가능한 값만 쓰세요."""


def analyze_ai_review(df: pd.DataFrame, params_list: list) -> dict:
    """26번 파라미터 시트의 계정별로 스마트샘플을 뽑아 Gemini에 구조화 분석을 요청한다.

    결과는 계정별 시트 1개(세로형: 섹션/항목/위험수준/내용/관련전표/비고)에 그 계정의
    내용을 전부 담는다 (2026-10-22 blue sky 요청 — 처음엔 전 계정을 '결과' 한 시트로
    합쳤으나, 요청 취지는 "계정별로 한 시트"였음). 시트명 = 계정명.
    섹션: 1.샘플링 → 2.계정요약 → 3.거래특징 → 4.위험요소(경영자주장별) → 5.감사인 제언 →
          6.종합결론 → 7.확인필요전표 → 8.샘플내역(실명+가명+선정사유) → 9.가명대조
    mapping_list AI_INJECT는 src_sheet에 계정명(예: 보통예금)을 적으면 26_..._계정명 시트를 찾는다.
    """
    import json

    targets = [(_nv(p.get('계정과목', '')), _ai_sampling_config(p))
               for p in params_list if _nv(p.get('계정과목', ''))]
    if not targets:
        return {'결과': pd.DataFrame({'안내': ['계정과목 파라미터 없음']})}

    company_name = os.path.basename(_COMPANY_DIR) if _COMPANY_DIR else ''
    client, model_name, config = _get_gemini_client_and_config()
    name_re, variants = _ai_client_name_regex(df)

    rows = []

    def _add(acct, sec, item, content='', level='', jids='', note=''):
        rows.append({'계정과목': acct, '섹션': sec, '항목': item, '위험수준': level,
                     '내용': content, '관련전표': jids, '비고': note})

    def _won(v):
        try:
            return f'{float(v):,.0f}'
        except (TypeError, ValueError):
            return ''

    for acct, cfg in targets:
        m = _ai_build_material(df, acct, cfg, name_re, variants)
        if m is None:
            continue
        sample = m['sample']
        jid_lookup = {}
        if COL_JOURNAL_ID in sample.columns:
            for _, r in sample.iterrows():
                jid_lookup.setdefault(str(r[COL_JOURNAL_ID]), r)

        mix_txt = ', '.join(f'{k} {v:.0%}' for k, v in cfg['구성'].items())
        reason_cnt = sample['샘플선정사유'].str.replace(r'\(.*\)', '', regex=True).value_counts()
        sec = '1. 샘플링'
        _add(acct, sec, '전체거래수', f"{m['summary']['건수']:,}건")
        _add(acct, sec, '샘플크기', f"{len(sample):,}건 (샘플링비율 {cfg['샘플링비율']:.0%}, "
                                    f"최소 {cfg['최소건수']}·최대 {cfg['최대건수']}건)")
        _add(acct, sec, '스마트샘플링 구성', mix_txt)
        _add(acct, sec, '실제 선정 내역', ', '.join(f'{k} {v}건' for k, v in reason_cnt.items()))
        if cfg['중점검토사항']:
            _add(acct, sec, '중점검토사항', cfg['중점검토사항'])

        print(f'    [AI검토] {acct} → 샘플 {len(sample)}건/{m["summary"]["건수"]:,}건, '
              f'Gemini({model_name}) 호출 중...', flush=True)
        try:
            prompt = _build_ai_review_prompt(company_name, acct, m, cfg)
            resp = client.models.generate_content(model=model_name, contents=prompt, config=config)
            data = json.loads(resp.text)
        except Exception as e:
            print(f'    [AI검토] {acct} 오류: {e}', flush=True)
            _add(acct, '6. 종합결론', '결론', 'API오류', note=str(e))
            data = None

        if data is not None:
            for sec, keys in (('2. 계정요약', ('계정성격', '거래규모', '거래패턴', '전기대비증감')),
                              ('3. 거래특징', ('주요거래처', '금액분포', '거래주기'))):
                for k in keys:
                    _add(acct, sec, k, data.get(k, ''))
            for rk in data.get('위험요소') or []:
                jids = [str(j).strip() for j in (rk.get('관련전표번호') or [])]
                _add(acct, '4. 위험요소', rk.get('경영자주장', ''),
                     f"[사례] {rk.get('주요사례', '')}\n[평가근거] {rk.get('평가근거', '')}\n"
                     f"[제안감사절차] {rk.get('제안감사절차', '')}",
                     level=rk.get('위험수준', ''),
                     jids=', '.join(j if j in jid_lookup else f'{j}(샘플외)' for j in jids))
            for i, tip in enumerate(data.get('감사인제언') or [], 1):
                _add(acct, '5. 감사인 제언', f'제언{i}', tip)
            sec = '6. 종합결론'
            _add(acct, sec, '위험평가', level=data.get('위험평가', ''))
            _add(acct, sec, '결론', data.get('결론', ''))
            _add(acct, sec, '결론근거', data.get('결론근거', ''))
            _add(acct, sec, '주요특이사항', data.get('주요특이사항', ''))
            _add(acct, sec, '추가확인사항', data.get('추가확인사항', ''))
            for item in data.get('확인필요전표') or []:
                jid = str(item.get('전표번호', '')).strip()
                r = jid_lookup.get(jid)
                if r is None:
                    note = '원본 샘플에서 전표번호 미확인 — AI 응답 그대로 기재'
                else:
                    note = (f"{pd.to_datetime(r[COL_DATE]):%Y-%m-%d} / {r.get(COL_CLIENT, '')} / "
                            f"차 {_won(r[COL_DEBIT])} / 대 {_won(r[COL_CREDIT])}")
                _add(acct, '7. 확인필요전표', jid, item.get('확인사유', ''), jids=jid, note=note)

        for _, r in sample.iterrows():
            cli = r.get(COL_CLIENT, '')
            _add(acct, '8. 샘플내역', str(r.get(COL_JOURNAL_ID, '')),
                 f"{r['_date']:%Y-%m-%d} / {cli}({get_safe_client_name(cli)}) / {r.get(COL_DESC, '')} / "
                 f"차 {_won(r[COL_DEBIT])} / 대 {_won(r[COL_CREDIT])} / 상대계정: {r['상대계정']}",
                 note=r['샘플선정사유'])

        # AI 답변에 나오는 가명(Client_###)을 실명으로 되짚을 수 있게 이 계정에서 쓴 가명만 정리
        used = set(sample[COL_CLIENT].dropna().astype(str).str.strip()) if COL_CLIENT in sample.columns else set()
        if not m['clients'].empty:
            used |= {real for real, alias in GLOBAL_SAFE_MAP.items()
                     if alias in set(m['clients']['거래처(가명)'])}
        for real in sorted(used, key=lambda x: GLOBAL_SAFE_MAP.get(x, '')):
            if real in GLOBAL_SAFE_MAP:
                _add(acct, '9. 가명대조', GLOBAL_SAFE_MAP[real], real)

    if not rows:
        return {'결과': pd.DataFrame({'결과': ['분석 대상 없음']})}
    out = {}
    all_df = pd.DataFrame(rows)
    for acct, g in all_df.groupby('계정과목', sort=False):
        sname = _safe_sheet(re.sub(r'[\/*?:\[\]]', '', str(acct))[:17])
        if sname in out:
            sname = _safe_sheet(f'{sname[:14]}_{len(out) + 1}')
        out[sname] = g.drop(columns=['계정과목']).reset_index(drop=True)
    return out


# ── 16. 데이터·헤더 확인 ──────────────────────────────────────────────────────
def analyze_header_check(df: pd.DataFrame, params_list: list) -> pd.DataFrame:
    required = [(COL_DEBIT,'차변'),(COL_CREDIT,'대변'),(COL_ACCOUNT,'계정명'),
                (COL_CLIENT,'거래처명'),(COL_DATE,'전표일자'),(COL_JOURNAL_ID,'전표번호')]
    rows = [{'항목': name, '인식': 'O' if col in df.columns else 'X',
              '실제컬럼': col if col in df.columns else '없음'} for col, name in required]
    gc = _get_gubun_col(df)
    if gc:
        rows.append({'항목':'구분(당기/전기)','인식':'O','실제컬럼':str(df[gc].unique().tolist())})
    rows.append({'항목':'총 행수','인식':'-','실제컬럼':str(len(df))})
    rows.append({'항목':'전체 컬럼','인식':'-','실제컬럼':str(list(df.columns))})
    return pd.DataFrame(rows)


# ── 17. 거래처 분석 ───────────────────────────────────────────────────────────
def analyze_client_detail(df: pd.DataFrame, params_list: list) -> dict:
    UNIT_COL = '전표관리단위'
    COST_COL = '비용구분'
    has_unit_col = UNIT_COL in df.columns
    has_cost_col = COST_COL in df.columns
    out = {}

    # 작업명이 같은 여러 행(예: 같은 거래처를 계정과목별로 행을 나눠 기재)은
    # 시트명(거래처_{작업명})이 겹친다. 예전엔 행별로 바로 out[sname]에 덮어써서
    # 마지막 행의 결과만 남고 앞선 행은 조용히 사라졌다(2026-09-09 samdong
    # task_list_samdong.xlsx 17번에서 "농협경제지주"를 제품매출-국내/상품매출-국내
    # 두 행으로 나눠 적었더니 한 계정만 나온다고 blue sky가 발견). 행별로 걸러낸
    # 거래를 먼저 작업명별로 모아뒀다가, 작업명 단위로 합쳐서 한 번에 집계한다.
    job_frames = {}   # job_name -> [filtered DataFrame, ...]
    job_extra  = {}   # job_name -> extra_cols (해당 작업명에서 먼저 나온 값 사용)
    job_split  = set()  # 표시방식 '분리'가 한 행이라도 지정된 작업명

    for i, p in enumerate(params_list, 1):
        accts    = [a.strip() for a in str(p.get('계정과목','')).split(',')
                    if a.strip() and a.strip().lower() not in ('nan','(전체)','')]
        clients  = [c.strip() for c in str(p.get('거래처명','')).split(',')
                    if c.strip() and c.strip().lower() not in ('nan','')]
        # 적요(2026-10-26 blue sky 요청): 기재 시 계정과목·거래처명·금액열 조건에 더해
        # 적요 부분일치(콤마로 여러 개=OR)도 만족하는 거래만 추출. 공란이면 기존과 동일
        desc_key = next((k for k in p.keys() if '적요' in str(k)), None)
        descs    = [d.strip() for d in str(p.get(desc_key, '') if desc_key else '').split(',')
                    if d.strip() and d.strip().lower() not in ('nan','none','')]
        vtype    = _nv(p.get('금액열',''), blank_vals=('nan','none','')) or 'both'
        if vtype not in ('차변','대변','both'): vtype = 'both'
        job_name = _nv(p.get('작업명','')) or f'거래처{i:02d}'
        # 관리단위/비용구분(선택, samdong 등 원장에 '전표관리단위'(본사/2공장 등)·
        # '비용구분'(판관/제조 등) 컬럼이 있는 회사 전용): 작업(행)별로 Y 지정 시
        # 월별합산을 해당 컬럼별로도 나눠서 추출
        unit_key = next((k for k in p.keys() if '관리단위' in str(k)), None)
        split_unit = has_unit_col and bool(unit_key) and \
            _nv(str(p.get(unit_key, '')), blank_vals=('nan','none','')).strip().upper() in ('Y', 'O', 'TRUE')
        cost_key = next((k for k in p.keys() if '비용구분' in str(k)), None)
        split_cost = has_cost_col and bool(cost_key) and \
            _nv(str(p.get(cost_key, '')), blank_vals=('nan','none','')).strip().upper() in ('Y', 'O', 'TRUE')
        # 거래처명·적요 둘 다 공란이면 전 거래가 잡히므로 건너뜀 (적요만 있으면 적요 기준 추출)
        if not clients and not descs: continue

        mask_a = pd.Series(True, index=df.index) if not accts else pd.Series(False, index=df.index)
        for acct in accts: mask_a |= _account_match_flexible(df[COL_ACCOUNT], acct)
        mask_c = pd.Series(True, index=df.index) if not clients else pd.Series(False, index=df.index)
        cli_col = df[COL_CLIENT].fillna('').astype(str)
        for cli in clients: mask_c |= cli_col.str.contains(cli, na=False, regex=False)
        mask_d = pd.Series(True, index=df.index) if not descs else pd.Series(False, index=df.index)
        if descs:
            desc_col = df[COL_DESC].fillna('').astype(str) if COL_DESC in df.columns \
                else pd.Series('', index=df.index)
            for d in descs: mask_d |= desc_col.str.contains(d, na=False, regex=False)

        filtered = df[mask_a & mask_c & mask_d].copy()
        if filtered.empty: continue
        if vtype == '차변': filtered = filtered[filtered[COL_DEBIT]  != 0]
        elif vtype == '대변': filtered = filtered[filtered[COL_CREDIT] != 0]
        if filtered.empty: continue
        # 거래처별 개별 표용: 파라미터에 적은 거래처명(키워드) 기준으로 태깅
        # (한 키워드가 여러 실제 거래처명에 걸려도 입력한 이름 하나로 묶임).
        # 거래처명 없이 적요만 지정한 행은 적요 키워드별로 태깅
        key_col, keys = (COL_CLIENT, clients) if clients else (COL_DESC, descs)
        f_key = filtered[key_col].fillna('').astype(str)
        filtered['_거래처키'] = ''
        for k in reversed(keys):
            filtered.loc[f_key.str.contains(k, na=False, regex=False), '_거래처키'] = k
        if split_unit: filtered[UNIT_COL] = filtered[UNIT_COL].astype(str).str.strip()
        if split_cost: filtered[COST_COL] = filtered[COST_COL].astype(str).str.strip()

        job_frames.setdefault(job_name, []).append(filtered)
        job_extra.setdefault(job_name, ([UNIT_COL] if split_unit else []) + ([COST_COL] if split_cost else []))
        # 표시방식(2026-10-16 blue sky 요청, 23번과 동일): '분리'면 건별 상세 시트를
        # 차변 거래 / 대변 거래 시트로 나눠 출력(월별 표는 이미 차·대 열이 나뉘어 있어 그대로)
        disp_key = next((k for k in p.keys() if '표시방식' in str(k)), None)
        if disp_key and '분리' in _nv(str(p.get(disp_key, '')), blank_vals=('nan', 'none', '')):
            job_split.add(job_name)

    for job_name, frames in job_frames.items():
        filtered = pd.concat(frames, ignore_index=True) if len(frames) > 1 else frames[0]
        extra_cols = job_extra[job_name]

        filtered['YM'] = pd.to_datetime(filtered[COL_DATE], errors='coerce').dt.strftime('%Y-%m')

        # 월별합산: 거래처명·계정명별로 나눠서 집계(2026-09-01 blue sky 요청 —
        # 기존엔 파라미터에 걸린 계정을 전부 합쳐 월별 1줄로만 보여줘 계정별 구분이
        # 안 되고 거래처명도 빠져 있었음). 행 = 거래처명×계정명(×관리단위·비용구분,
        # 지정 시), 열 = 실제 발생월(YM) + 기간 전체 차변/대변/합계.
        # 월별 칸은 차변/대변 열로 나눠 출력(2026-11-09 blue sky 요청 — 기존엔 차변+대변을
        # 더한 값 한 칸이라 외상매출금처럼 양방향 계정은 발생·회수가 섞여 의미가 불분명했음).
        # 열 순서: 2025-01_차변, 2025-01_대변, 2025-02_차변, ...
        ym_cols = sorted(filtered['YM'].dropna().unique().tolist())
        group_cols = [COL_CLIENT, COL_ACCOUNT] + extra_cols
        # 거래처명 빈칸(NaN) 행은 pivot/groupby에서 통째로 빠지므로 표시용 값으로 채워 집계
        # (적요만으로 추출하면 거래처 없는 거래가 많아 월별합산이 상세보다 작게 나왔음, 2026-10-26)
        gsrc = filtered.assign(**{COL_CLIENT: filtered[COL_CLIENT].fillna('').astype(str)
                                  .str.strip().replace('', '(거래처 미기재)'),
                                  COL_DEBIT: filtered[COL_DEBIT].fillna(0),
                                  COL_CREDIT: filtered[COL_CREDIT].fillna(0)})
        pv = gsrc.pivot_table(index=group_cols, columns='YM',
                              values=[COL_DEBIT, COL_CREDIT], aggfunc='sum', fill_value=0)
        ym_side_cols = [(side_col, ym) for ym in ym_cols for side_col in (COL_DEBIT, COL_CREDIT)]
        pv = pv.reindex(columns=pd.MultiIndex.from_tuples(ym_side_cols), fill_value=0)
        pv.columns = [f"{ym}_{'차변' if side_col == COL_DEBIT else '대변'}" for side_col, ym in pv.columns]
        pivot = pv.reset_index()
        totals = (gsrc.groupby(group_cols)
                  .agg(차변합계=(COL_DEBIT, 'sum'), 대변합계=(COL_CREDIT, 'sum'))
                  .reset_index())
        totals['합계'] = totals['차변합계'] + totals['대변합계']
        monthly = pivot.merge(totals, on=group_cols, how='left')
        monthly = monthly.sort_values([COL_CLIENT, '합계'], ascending=[True, False]).reset_index(drop=True)

        dc = [c for c in ['구분', COL_DATE, COL_JOURNAL_ID, COL_ACCOUNT,
                           COL_DEBIT, COL_CREDIT, COL_CLIENT, COL_DESC]
              + extra_cols if c in filtered.columns]
        sname = _safe_sheet(re.sub(r"[^가-힣a-zA-Z0-9]","",job_name)[:18])
        split_dc = job_name in job_split

        def _put_detail(name_fn, frame):
            """건별 상세 저장. 분리 모드면 차변/대변 거래를 각각 반대편 금액 열을 뺀 시트로."""
            if not split_dc:
                out[_safe_sheet(name_fn(''))] = frame.reset_index(drop=True)
                return
            for d, col, other in (('차', COL_DEBIT, COL_CREDIT), ('대', COL_CREDIT, COL_DEBIT)):
                part = frame[frame[col].fillna(0) != 0]
                if not part.empty:
                    out[_safe_sheet(name_fn(d))] = part.drop(columns=[other], errors='ignore').reset_index(drop=True)

        # 분리 시 통합 상세 = "{작업명}_차"/"{작업명}_대"
        _put_detail(lambda d: f'{sname}_{d}' if d else sname, filtered[dc])
        out[sname + '_월별합산'] = monthly

        # 거래처별 개별 표(2026-10-16 blue sky 요청): 한 작업명에 거래처를 여러 개
        # 적으면 위 시트들은 거래처가 섞여 나와 조서 매핑이 어렵다. 거래처마다
        # 별도 시트 "{작업명}_{거래처명}"을 만들고, 21번 총계정원장과 같은 고정
        # 레이아웃(행=1~12월 고정+합계, 열=차변합계·대변합계·차변건수·대변건수)으로
        # 출력해 mapping_list에서 고정 범위(B4:C15 등)로 옮길 수 있게 한다.
        years = sorted(pd.to_datetime(filtered[COL_DATE], errors='coerce')
                       .dt.year.dropna().astype(int).unique().tolist())
        all_ym = pd.DataFrame({'YM': [f'{y}-{m:02d}' for y in years for m in range(1, 13)]})
        used_names = set()
        for cli_key in dict.fromkeys(filtered['_거래처키']):
            if not cli_key: continue
            sub = filtered[filtered['_거래처키'] == cli_key]
            dr  = sub[sub[COL_DEBIT].fillna(0)  != 0]
            cr  = sub[sub[COL_CREDIT].fillna(0) != 0]
            da  = dr.groupby('YM').agg(차변합계=(COL_DEBIT, 'sum'), 차변건수=(COL_DEBIT, 'count')).reset_index()
            ca  = cr.groupby('YM').agg(대변합계=(COL_CREDIT, 'sum'), 대변건수=(COL_CREDIT, 'count')).reset_index()
            tbl = (all_ym.merge(da, on='YM', how='left').merge(ca, on='YM', how='left')
                   .fillna(0)[['YM', '차변합계', '대변합계', '차변건수', '대변건수']])
            tbl['차변건수'] = tbl['차변건수'].astype(int)
            tbl['대변건수'] = tbl['대변건수'].astype(int)
            tbl = tbl.rename(columns={'YM': '월'})
            total = {'월': '합  계', **{c: tbl[c].sum() for c in tbl.columns[1:]}}
            tbl = pd.concat([tbl, pd.DataFrame([total])], ignore_index=True)

            # 시트명은 31자 이내로 온전히 보존돼야 mapping_list가 찾으므로 거래처명 쪽을 자름
            cli_clean = re.sub(r"[^가-힣a-zA-Z0-9]", "", cli_key)
            base = f'{sname}_{cli_clean[:max(1, 31 - len(sname) - 1)]}'
            cs, n = base, 2
            while cs in used_names or cs in out:
                cs = f'{base[:31 - len(str(n)) - 1]}_{n}'; n += 1
            used_names.add(cs)
            out[_safe_sheet(cs)] = tbl

            # 거래처별 건별 상세(2026-10-16 blue sky 요청). 시트명을 "{작업명}_상세_{거래처}"로
            # 두는 이유: "{작업명}_{거래처}_상세"로 하면 data_injector.resolve_sheet()의
            # 부분일치 탐색에서 월별 표 시트를 가리키는 src_sheet 값에 상세 시트도 걸린다.
            # 분리 시 "{작업명}_상세차_{거래처}"/"{작업명}_상세대_{거래처}" — 방향을 거래처명
            # 앞에 둬야 부분일치 탐색에서 통합 이름("_상세_{거래처}")·월별 표와 겹치지 않음
            def _ds_name(d, _cli=cli_clean):
                head = f'{sname}_상세{d}'
                ds_base = f'{head}_{_cli[:max(1, 31 - len(head) - 1)]}'
                ds, n = ds_base, 2
                while ds in used_names or ds in out:
                    ds = f'{ds_base[:31 - len(str(n)) - 1]}_{n}'; n += 1
                used_names.add(ds)
                return ds
            _put_detail(_ds_name, sub[dc])

    return out or {'안내': pd.DataFrame({'안내':['파라미터에 거래처명이 없습니다.']})}


# ── 18. 벤포드 이탈 상세 추출 ────────────────────────────────────────────────
def analyze_benford_deviation(df: pd.DataFrame, params_list: list) -> dict:
    targets, threshold, max_per = [], 0.03, 500
    for p in params_list:
        acct = _nv(p.get('계정과목',''))
        col  = _nv(p.get('금액열',''), blank_vals=('nan','none','')) or '차변'
        if col not in ('차변','대변'): col = '차변'
        if acct: targets.append((acct, col))
        t = _safe_float(p.get('임계값'), 0.03)
        if 0.001 <= t <= 0.3: threshold = t
        m = p.get('최대건수')
        if m:
            try: max_per = int(m)
            except Exception: pass
    if not targets: targets = list(DEFAULT_BENFORD_TARGETS)

    all_detail, summary_rows = [], []
    for acct, direction in targets:
        tcol   = COL_DEBIT if direction == '차변' else COL_CREDIT
        mask   = _account_match_flexible(df[COL_ACCOUNT], acct)
        subset = df[mask & (df[tcol] > 0)].copy()
        n      = len(subset)
        if n < BENFORD_MIN_ROWS:
            summary_rows.append({'계정':acct,'방향':direction,'선행자릿수':'-','이탈정도':'-',
                                  '추출건수':'-','전체건수':n,'비고':'데이터 부족'})
            continue
        subset['Digit'] = subset[tcol].apply(get_first_digit)
        dg     = subset[subset['Digit'] >= 1]['Digit']
        counts = dg.value_counts(normalize=True).sort_index()
        deviant_set = {d for d in range(1,10) if abs(counts.get(d,0)-BENFORD_PROBS[d]) >= threshold}
        if not deviant_set:
            summary_rows.append({'계정':acct,'방향':direction,'선행자릿수':'-','이탈정도':'-',
                                  '추출건수':'-','전체건수':n,'비고':'임계값 이상 이탈 없음'})
            continue
        deviant_df = subset[subset['Digit'].isin(deviant_set)].copy()
        deviant_df['이탈정도'] = deviant_df['Digit'].map(
            lambda d: round(counts.get(d,0)-BENFORD_PROBS[d],3))
        out_cols = [c for c in ['구분', COL_DATE, COL_JOURNAL_ID, COL_ACCOUNT, COL_CLIENT, COL_DESC,
                                 tcol, 'Digit', '이탈정도'] if c in deviant_df.columns]
        for d in sorted(deviant_set):
            sub = deviant_df[deviant_df['Digit'] == d].head(max_per)
            summary_rows.append({'계정':acct,'방향':direction,'선행자릿수':d,
                                  '이탈정도':round(counts.get(d,0)-BENFORD_PROBS[d],3),
                                  '추출건수':len(sub),
                                  '전체건수':int((deviant_df['Digit']==d).sum()),'비고':''})
            exp = sub[[c for c in out_cols if c in sub.columns]].copy()
            exp['계정분류'] = f'{acct}({direction})'
            all_detail.append(exp)

    out = {}
    if summary_rows: out['벤포드이탈_요약'] = pd.DataFrame(summary_rows)
    if all_detail:   out['벤포드이탈_상세'] = pd.concat(all_detail, ignore_index=True)
    return out or {'벤포드이탈': pd.DataFrame({'결과':['추출 데이터 없음']})}


# ── 19. 월별 전계정 분석 ──────────────────────────────────────────────────────
def analyze_monthly_full_account(df: pd.DataFrame, params_list: list) -> pd.DataFrame:
    work = df.copy()
    work['Month'] = pd.to_datetime(work[COL_DATE], errors='coerce').dt.month
    grp = ['구분', COL_ACCOUNT, 'Month'] if '구분' in work.columns else [COL_ACCOUNT, 'Month']
    return work.groupby(grp)[[COL_DEBIT, COL_CREDIT]].sum().reset_index()


# ── 전기 계정별_거래처별명세 공용 헬퍼 (20번·27번에서 공유) ─────────────────────
def _find_prev_detail_file(prev_dir: str):
    """data/previous 폴더에서 전기 계정별_거래처별명세 파일 경로 탐색. 없으면 None."""
    if not os.path.isdir(prev_dir):
        return None
    for f in sorted(os.listdir(prev_dir)):
        if ('계정별' in f or '거래처별' in f) and f.endswith('.xlsx') and not f.startswith('~$'):
            if '명세' in f or '거래처별' in f:
                return os.path.join(prev_dir, f)
    return None


def _find_prev_sheet(prev_sheets: list, acct_name: str):
    """계정명과 가장 근접한 전기명세 시트명을 찾는다 (공백/특수문자 정규화 후 매칭)."""
    if acct_name in prev_sheets:
        return acct_name
    norm = acct_name.replace(' ', '')
    for s in prev_sheets:
        if s.replace(' ', '') == norm:
            return s
    norm2 = re.sub(r'[\s()（）]', '', acct_name)
    for s in prev_sheets:
        if re.sub(r'[\s()（）]', '', s) == norm2:
            return s
    # graphy류: "15_상품(14600)"처럼 앞에 "번호_" 접두, 끝에 "(계정코드)" 접미가
    # 붙는 시트명 — 접두/접미를 뗀 핵심 계정명이 정확히 일치하는지 먼저 확인한다.
    # 아래 느슨한 부분매칭(포함관계)보다 우선해야, '상품' 조회가 '15_상품(14600)'
    # 대신 '12_파생상품자산(14000)'처럼 부분 포함하는 다른 시트로 잘못 매칭되는
    # 사고를 막을 수 있다 (2026-09-02, graphy 파일 인식 확인 중 발견).
    for s in prev_sheets:
        core = re.sub(r'\(\d+\)$', '', re.sub(r'^\d+_', '', s))
        if re.sub(r'[\s()（）]', '', core) == norm2:
            return s
    for s in prev_sheets:
        if acct_name in s or s in acct_name:
            return s
    return None


def _find_prev_header_row(raw: pd.DataFrame) -> int:
    """엑셀 상단에 회사명/기간 등 안내행이 섞여 있어도(예: graphy '거래처원장(잔액)'
    export는 실제 헤더가 5번째 행) '거래처'·'잔' 키워드가 모두 있는 헤더 행을 찾는다.
    ERP export는 '거 래 처 명'처럼 글자 사이에 공백이 끼기도 해서 셀마다 공백을
    전부 제거한 뒤 비교한다. 못 찾으면 0(첫 행이 헤더인 기존 sejoong 형식 그대로)."""
    limit = min(len(raw), 20)
    for i in range(limit):
        cells = [re.sub(r'\s+', '', str(v)) for v in raw.iloc[i] if pd.notna(v)]
        if len(cells) < 3:
            continue  # 제목행("거래처원장(잔액)" 등 셀 1~2개)은 헤더가 아니므로 제외
        key_cells = [c for c in cells if '거래처' in c or '관리번호' in c]
        bal_cells = [c for c in cells if c and '잔' in c and c not in key_cells]
        if key_cells and bal_cells:
            return i
    return 0


def _load_prev_balances(prev_xl: pd.ExcelFile, sheet_name: str, acct_name: str = None,
                         require_acct_col: bool = False, sheet_confirmed: bool = False) -> dict:
    """전기명세 시트에서 {거래처명: 잔액} 딕셔너리 로드.
    - 상단에 안내행(회사명/기간 등)이 섞여 있어도 실제 헤더 행을 자동 탐색한다
      (graphy '거래처원장(잔액)' export처럼 헤더가 5번째 행에 있는 경우 대응).
    - 헤더 글자 사이 공백(예: '거 래 처 명')도 제거한 뒤 매칭한다.
    - 시트 안에 '계정명' 열이 있으면(한 시트에 여러 계정이 섞여 있는 경우 — 예:
      sejoong '외상매출금(상품)' 시트가 상품-3D/PLM/S&C/정보기술 등 하위계정을
      계정명 열로만 구분해 함께 담고 있는 경우) acct_name과 일치하는 행만 남기고,
      계정명 열이 없거나 acct_name이 주어지지 않으면 시트 전체를 대상으로 한다.
    - require_acct_col=True면 계정명 열이 없는 시트는 통째로 {} 반환한다 — 시트명이
      계정명과 이미 일치해서 호출된 게 아니라 여러 시트를 훑는 상황(계정명 열 없이
      '사업부구분/거래처/잔액'만 있고 실제 계정명은 상단 '계정과목 :' 안내행에만
      적힌 sejoong '선급금'/'미수대매금' 같은 시트 등)에서, 소속 계정을 확인할 길이
      없는 시트 데이터를 엉뚱한 계정에 잘못 합산하는 사고를 막기 위함
      (2026-09-02, graphy 파일 인식 확인 중 발견).
    - sheet_confirmed=True(시트명 자체가 이미 acct_name과 일치해서 호출된 경우)면서
      계정명 열에 서로 다른 값이 실제로 여러 개 섞여 있지 않고 사실상 1개뿐이면
      acct_name과 글자가 완전히 같지 않아도(오탈자·표기차 — 예: sejoong 일부 시트는
      시트명은 '미수금(...)'인데 계정명 열엔 '미수대매금(...)'으로 적혀있음) 필터링
      하지 않고 시트 전체를 그대로 쓴다 — 시트명 매칭이 이미 계정을 특정했다고
      신뢰하는 것. 계정명 열에 서로 다른 값이 여러 개 섞여 있는 진짜 번들 시트는
      sheet_confirmed 여부와 무관하게 항상 정확히 필터링한다.
    - '코드'는 있는데 거래처명이 비어있는 행(graphy의 'NOCODE' 조정성 잔액 등)은
      거래처명 없이 버리지 않고 '(거래처미지정)'으로 남긴다 — 합계 행(코드란에
      '합계' 표기)만 제외한다."""
    raw = pd.read_excel(prev_xl, sheet_name=sheet_name, header=None)
    if raw.empty:
        return {}
    header_row = _find_prev_header_row(raw)
    header_vals = [re.sub(r'\s+', '', str(v)) if pd.notna(v) else '' for v in raw.iloc[header_row]]
    pdf = raw.iloc[header_row + 1:].copy()
    pdf.columns = header_vals

    vendor_col = next((c for c in pdf.columns if c and '거래처' in c), None)
    if not vendor_col:
        # '거래처' 열이 없는 시트(예: samdong 차입금 전기명세 — 은행명/종류/계좌번호/
        # 관리번호/만기/기말잔액 구성, 거래처 개념 대신 '관리번호'로 항목을 구분)도
        # 지원 — '관리번호' 열을 거래처 키로 대신 쓴다(2026-09-08).
        vendor_col = next((c for c in pdf.columns if c and '관리번호' in c), None)
    bal_col = next((c for c in pdf.columns if c and '잔' in c), None)
    if not bal_col:
        # samdong 장기차입금 시트처럼 잔액 컬럼명이 '기말잔액'이 아니라 '기말'
        # 하나뿐인 경우도 지원(2026-09-08 — 이 시트만 다른 차입금 시트들과
        # 헤더가 달라 '전기 명세 없음'으로 누락되던 문제).
        bal_col = next((c for c in pdf.columns if c == '기말'), None)
    if not vendor_col or not bal_col:
        return {}
    code_col = next((c for c in pdf.columns if c and '코드' in c), None)
    acct_col = next((c for c in pdf.columns if c == '계정명'), None)
    if acct_col is None and require_acct_col:
        return {}
    if acct_col is not None and acct_name:
        distinct_accts = pdf[acct_col].dropna().unique().tolist()
        if len(distinct_accts) > 1 or not sheet_confirmed:
            target = _normalize_account_for_match(acct_name)
            pdf = pdf[pdf[acct_col].apply(
                lambda v: _normalize_account_for_match(v) == target if pd.notna(v) else False)]

    # '관리번호'를 거래처 키로 쓰는 시트에서 관리번호가 비어 있는 행(samdong 사채·
    # 유동성사채처럼 관리번호 없이 은행명만 적힌 행)은 은행명을 키로 대신 쓴다 —
    # 이전엔 키가 비어 행 자체가 버려져 기초잔액이 0으로 누락됐음(2026-11-03).
    # '관리번호' 열은 samdong 전기명세에만 있어 타사 경로에는 영향 없음.
    alt_col = None
    if '관리번호' in vendor_col:
        alt_col = next((c for c in pdf.columns if c and ('은행' in c or '금융기관' in c)), None)

    balances = {}
    for _, row in pdf.iterrows():
        vendor = str(row[vendor_col]).strip() if pd.notna(row[vendor_col]) else ''
        if not vendor and alt_col and pd.notna(row[alt_col]):
            vendor = str(row[alt_col]).strip()
        code = str(row[code_col]).strip() if code_col and pd.notna(row[code_col]) else ''
        label = re.sub(r'\s+', '', vendor) or re.sub(r'\s+', '', code)
        if label in ('합계:', '합계', 'nan', ''):
            continue
        try:
            bal = float(row[bal_col]) if pd.notna(row[bal_col]) else 0
        except (ValueError, TypeError):
            bal = 0
        if not vendor:
            vendor = '(거래처미지정)'
        balances[vendor] = balances.get(vendor, 0) + bal
    return balances


def _find_prev_account_balances(prev_xl, acct_name: str):
    """계정명을 기준으로 전기명세 파일 전체에서 {거래처명: 잔액}을 찾는다.
    1) 시트명이 계정명과 일치하는 시트를 우선 시도(시트 안에 계정명 열이 더 있으면
       그걸로 한 번 더 필터링 — 여러 계정이 한 시트에 섞여 있어도 정확히 구분됨).
    2) 실패하면 모든 시트를 훑어 계정명 열 값이 일치하는 행을 모아 합산한다 —
       계정별로 시트를 나누지 않고 계정명/거래처명/잔액을 한 시트에 죽 나열한
       형식(회사가 그렇게 통합해서 제출하는 경우)도 이 경로로 지원된다.
    못 찾으면 빈 딕셔너리."""
    if prev_xl is None:
        return {}
    sheet = _find_prev_sheet(prev_xl.sheet_names, acct_name)
    if sheet:
        balances = _load_prev_balances(prev_xl, sheet, acct_name, sheet_confirmed=True)
        if balances:
            return balances

    merged = {}
    for s in prev_xl.sheet_names:
        b = _load_prev_balances(prev_xl, s, acct_name, require_acct_col=True)
        for k, v in b.items():
            merged[k] = merged.get(k, 0) + v
    return merged


def _find_prev_balances_by_name(prev_xl, prev_name: str):
    """task_list '전기명세_계정명'으로 지정된 이름 전용 조회 — 이름 일부만 겹치는 시트로 넘어가지
    않는다. 시트명이 정확히(공백·괄호 무시) 같으면 그 시트, 아니면 '계정명' 열 값이 정확히 같은
    행이 있는 첫 시트. 못 찾으면 빈 딕셔너리(=기초 0, 로그 '전기 명세 없음').
    (2026-12-15 sejoong: 분개장 '미수대매금(국제항공권ADM)' / 명세 '미수대매금(국제항공권판매 ADM)'
    / 시트명 '미수금(국제항공권판매ADM)' — 기존 조회는 '미수대매금' 요약시트 합계를 가져왔음)"""
    if prev_xl is None or not prev_name:
        return {}
    norm = re.sub(r'[\s()（）]', '', prev_name)
    for s in prev_xl.sheet_names:
        if re.sub(r'[\s()（）]', '', s) == norm:
            b = _load_prev_balances(prev_xl, s, prev_name, sheet_confirmed=True)
            if b:
                return b
    for s in prev_xl.sheet_names:
        b = _load_prev_balances(prev_xl, s, prev_name, require_acct_col=True)
        if b:
            print(f'        └ 전기명세 시트 "{s}"에서 찾음')
            return b
    return {}


def _prev_balance_total(prev_xl, acct_name: str):
    """전기명세에서 계정명 전체 합산 잔액. 못 찾으면 None (표시 안 함)."""
    if prev_xl is None:
        return None
    balances = _find_prev_account_balances(prev_xl, acct_name)
    if not balances:
        return None
    return sum(balances.values())


def _current_ledger_open_balances(company_dir: str) -> dict:
    """data/current 폴더의 당기 계정별원장 파일(들)에서 계정별 기초잔액을 모아
    {계정명: 기초잔액} 딕셔너리로 반환한다 (4번 데이터개요의 '계정별원장_잔액표'와
    동일한 추출 로직 재사용 — 각 계정 시트의 '전기이월'/'기초잔액' 행 기준).
    data/previous 전기명세 파일이 없어도, 당기 계정별원장만 업로드돼 있으면
    유형자산 롤포워드(Phase 2)의 기초잔액을 채울 수 있도록 함(2026-09-01).
    파일이 없으면 빈 딕셔너리.
    """
    if not company_dir:
        return {}
    ledger_paths = _find_current_ledger_files(os.path.join(company_dir, 'data', 'current'))
    balances: dict = {}
    for path in ledger_paths:
        t = _build_ledger_balance_table(path)
        if t.empty or '계정명' not in t.columns:
            continue
        for _, r in t.iterrows():
            name = str(r['계정명']).strip()
            balances[name] = balances.get(name, 0) + (r['기초잔액'] or 0)
    return balances


def _current_ledger_open_balance(balances: dict, acct_name: str):
    """_current_ledger_open_balances() 결과에서 계정명(공백/괄호 정규화 후) 조회.
    없으면 None."""
    if not balances:
        return None
    if acct_name in balances:
        return balances[acct_name]
    norm = re.sub(r'[\s()（）]', '', acct_name)
    for k, v in balances.items():
        if re.sub(r'[\s()（）]', '', k) == norm:
            return v
    return None


# ── 20. 당기증감분석 (계정별 거래처별) ───────────────────────────────────────
_KOREAN_RE = re.compile(r'[가-힣]')


def _is_code_like(s: str) -> bool:
    """한글이 없고 공백도 없는 짧은 식별자(관리번호 등) 형태인지 — 실제 회사/거래처명
    (항상 한글 포함)과 구분해, 코드형 값에만 접두 토큰 매칭을 적용하기 위함."""
    s = str(s).strip()
    return bool(s) and not _KOREAN_RE.search(s) and ' ' not in s


def _leading_token(s: str) -> str:
    s = str(s).strip()
    return s.split(' ', 1)[0] if s else s


def _code_like_share(rows: list) -> float:
    """거래처명이 '#10925' / '#10925 기업구매자금'처럼 관리번호형인 행의 비율."""
    if not rows:
        return 0.0
    n = sum(1 for r in rows
            if _is_code_like(_leading_token(r['거래처명'])) and str(r['거래처명']).startswith('#'))
    return n / len(rows)


def _build_loan_kind_lookup(df: pd.DataFrame, prev_xl) -> tuple:
    """({관리번호: 종류}, 전기명세 관리번호 집합) — 종류는 당기 분개장 거래처명
    ('#10925 기업구매자금')의 설명부를 우선, 없으면 전기명세의 '종류' 열에서 가져온다.
    전기명세에 '관리번호' 열이 없는 회사는 집합이 비어 차입금 정리 형식이 발동하지 않는다
    (타사 결과 불변 보장)."""
    lookup, prev_ids = {}, set()
    try:
        for sheet in prev_xl.sheet_names:
            sdf = prev_xl.parse(sheet)
            sdf.columns = [str(c).strip() for c in sdf.columns]
            if '관리번호' not in sdf.columns:
                continue
            kinds = sdf['종류'] if '종류' in sdf.columns else [''] * len(sdf)
            for no, kind in zip(sdf['관리번호'], kinds):
                no, kind = str(no).strip(), str(kind).strip()
                if not no.startswith('#'):
                    continue
                prev_ids.add(no)
                if kind and kind != 'nan':
                    lookup.setdefault(no, kind)
    except Exception as e:
        print(f'    ⚠️ 전기명세 관리번호 읽기 실패: {e}')
    if not prev_ids:
        return lookup, prev_ids
    if COL_CLIENT in df.columns:
        for v in df[COL_CLIENT].dropna().astype(str).str.strip().unique():
            tok = _leading_token(v)
            if tok.startswith('#') and _is_code_like(tok) and tok != v:
                lookup[tok] = v[len(tok):].strip()
    return lookup, prev_ids


def _restructure_loan_rows(rows: list, acct_name: str, kind_lookup: dict) -> pd.DataFrame:
    """차입금류(관리번호형) 증감표 정리 — 2026-11-03 blue sky 요청.
    1) 거래처명은 관리번호만 남기고(같은 번호의 표기 변형은 합산) 설명은 '종류' 열로 분리
    2) 대출구분(구매자금/일반대출)별로 묶어 각 구분 아래 소계, 맨 아래 합계
    유동성대체는 계정별로 각각 집계되므로(장기차입금 감소 / 유동성장기부채 증가) 그대로 둔다."""
    amt_cols = ['기초잔액', '당기감소', '당기증가', '기말잔액']
    merged = {}
    for r in rows:
        tok = _leading_token(r['거래처명'])
        no = tok if (tok.startswith('#') and _is_code_like(tok)) else str(r['거래처명']).strip()
        m = merged.setdefault(no, {c: 0.0 for c in amt_cols})
        for c in amt_cols:
            m[c] += r.get(c, 0) or 0
    out = []
    for no, m in merged.items():
        if sum(abs(v) for v in m.values()) == 0:
            continue
        # 전기명세에 관리번호 없이 '농협구매'처럼 이름만 있는 행은 이름으로 구분
        kind = kind_lookup.get(no, '') or ('' if no.startswith('#') else no)
        out.append({'계정명': acct_name, '대출구분': '구매자금' if '구매' in kind else '일반대출',
                    '관리번호': no, '종류': kind, **m})
    if not out:
        return pd.DataFrame()
    df_out = pd.DataFrame(out)
    blocks = []
    for grp in ('일반대출', '구매자금'):
        g = df_out[df_out['대출구분'] == grp]
        if g.empty:
            continue
        g = g.sort_values('기말잔액', key=abs, ascending=False)
        sub = {c: g[c].sum() for c in amt_cols}
        sub.update({'계정명': acct_name, '대출구분': grp, '관리번호': f'{grp} 소계', '종류': ''})
        blocks += [g, pd.DataFrame([sub])]
    total = {c: df_out[c].sum() for c in amt_cols}
    total.update({'계정명': acct_name, '대출구분': '', '관리번호': '합  계', '종류': ''})
    blocks.append(pd.DataFrame([total]))
    return pd.concat(blocks, ignore_index=True)[['계정명', '대출구분', '관리번호', '종류'] + amt_cols]


def analyze_balance_movement(df: pd.DataFrame, params_list: list) -> dict:
    """전기 계정별_거래처별명세에서 기초잔액, 당기 분개장에서 증감 산출하여 기말잔액 계산.
    자산(차변): 기초잔액 + 당기증가(차변) - 당기감소(대변) = 기말잔액
    부채(대변): 기초잔액 + 당기증가(대변) - 당기감소(차변) = 기말잔액
    """
    global _COMPANY_DIR
    if _COMPANY_DIR is None:
        return {'잔액증감분석': pd.DataFrame({'오류': ['company_dir 미설정']})}

    prev_dir = os.path.join(_COMPANY_DIR, 'data', 'previous')
    prev_file = _find_prev_detail_file(prev_dir)
    if not prev_file:
        return {'잔액증감분석': pd.DataFrame({'오류': ['전기 계정별_거래처별명세 파일 없음']})}

    # ── 거래처 매핑 파일 탐색 ──
    vendor_mapping = {}
    for f in sorted(os.listdir(prev_dir)):
        if '매핑' in f and not f.startswith('~$'):
            map_path = os.path.join(prev_dir, f)
            try:
                if f.endswith('.csv'):
                    for enc in ['utf-8', 'cp949', 'euc-kr']:
                        try:
                            mdf = pd.read_csv(map_path, encoding=enc)
                            break
                        except UnicodeDecodeError:
                            continue
                else:
                    mdf = pd.read_excel(map_path)
                if '분개장거래처' in mdf.columns and '전기명세거래처' in mdf.columns:
                    for _, row in mdf.iterrows():
                        acct = str(row.get('계정명', '')).strip()
                        j_v = str(row.get('분개장거래처', '')).strip()
                        p_v = str(row.get('전기명세거래처', '')).strip()
                        if j_v and p_v and p_v not in ('nan', ''):
                            vendor_mapping[(acct, j_v)] = p_v
                    print(f'    └ 거래처 매핑: {len(vendor_mapping)}건')
            except Exception as e:
                print(f'    ⚠️ 매핑 파일 로드 실패: {e}')
            break

    # ── 파라미터 로드 (params_list → 직접 탐색 fallback) ──
    targets = []
    for p in params_list:
        acct = _nv(p.get('계정명', p.get('계정과목', '')))
        gubun = _nv(p.get('구분', ''))
        if acct and gubun in ('차변', '대변', '자산', '부채'):
            targets.append((acct, gubun, _nv(p.get(COL_PREV_ACCT_NAME, ''))))

    if not targets:
        task_path = os.path.join(
            _COMPANY_DIR, f'task_list_{os.path.basename(_COMPANY_DIR)}.xlsx')
        if os.path.isfile(task_path):
            txl = pd.ExcelFile(task_path)
            for s in txl.sheet_names:
                if '증감' in s and ('거래처' in s or '계정' in s or '게정' in s):
                    tdf = pd.read_excel(txl, sheet_name=s, header=None)
                    for i, row in tdf.iterrows():
                        vals = [str(v).strip() for v in row if pd.notna(v)]
                        if '구분' in vals:
                            hdr = [str(v).strip() if pd.notna(v) else '' for v in row]
                            pc = hdr.index(COL_PREV_ACCT_NAME) if COL_PREV_ACCT_NAME in hdr else None
                            for j in range(i + 1, len(tdf)):
                                drow = tdf.iloc[j]
                                a = str(drow.iloc[0]).strip() if pd.notna(drow.iloc[0]) else ''
                                g = str(drow.iloc[1]).strip() if len(drow) > 1 and pd.notna(drow.iloc[1]) else ''
                                pn = (str(drow.iloc[pc]).strip()
                                      if pc is not None and len(drow) > pc and pd.notna(drow.iloc[pc]) else '')
                                if a and a not in ('nan', '') and g in ('차변', '대변', '자산', '부채'):
                                    targets.append((a, g, pn))
                            break
                    break

    if not targets:
        return {'잔액증감분석': pd.DataFrame({'안내': ['파라미터에 계정명/구분이 없습니다.']})}

    print(f'    └ 분석 대상: {len(targets)}개 계정')

    # ── 전기 명세 ExcelFile ──
    prev_xl = pd.ExcelFile(prev_file)
    kind_lookup, prev_loan_ids = _build_loan_kind_lookup(df, prev_xl)

    # ── 계정별 분석 실행 ──
    all_results = {}

    for acct_name, gubun, prev_name in targets:
        is_asset = gubun in ('차변', '자산')

        if prev_name:
            prev_balances = _find_prev_balances_by_name(prev_xl, prev_name)
            print(f'      {acct_name}: 전기명세 계정명 "{prev_name}"로 기초잔액 조회')
        else:
            prev_balances = _find_prev_account_balances(prev_xl, acct_name)
        if prev_balances:
            print(f'      {acct_name}: 전기 {len(prev_balances)}건')
        else:
            print(f'      {acct_name}: 전기 명세 없음')

        mask = _account_match_flexible(df[COL_ACCOUNT], acct_name)
        # 잔액증감(재무상태표 계정) 분석에서 정확 일치 계정이 없어 유사매칭으로
        # 대체될 때 '이자' 계정(예: '사채' → '사채이자')은 손익 계정이라 잔액 증감에
        # 섞이면 안 되므로 제외한다(2026-11-03, samdong 사채 시트에서 발견).
        # 정확 일치가 있으면 이 단계는 아무것도 바꾸지 않는다.
        if '이자' not in acct_name and not _account_match_exact(df[COL_ACCOUNT], acct_name).any():
            mask = mask & ~df[COL_ACCOUNT].astype(str).str.contains('이자', na=False)
        if COL_OPENING_TRANSFER in df.columns:
            mask = mask & ~df[COL_OPENING_TRANSFER].fillna(False).astype(bool)
        current = df[mask].copy()

        journal_vendors = {}
        if not current.empty and COL_CLIENT in current.columns:
            for vendor, group in current.groupby(COL_CLIENT):
                v = str(vendor).strip()
                if v and v != 'nan':
                    journal_vendors[v] = {
                        'debit': group[COL_DEBIT].sum() if COL_DEBIT in group.columns else 0,
                        'credit': group[COL_CREDIT].sum() if COL_CREDIT in group.columns else 0,
                    }

        if not prev_balances and not journal_vendors:
            continue

        # 전기명세가 '거래처' 대신 '관리번호'(짧은 코드, 예: "#10925")로만 항목을
        # 구분하는 시트(samdong 차입금류)일 때, 당기 거래처명(관리항목1: "#10925
        # 기업구매자금"처럼 관리번호+설명이 붙은 텍스트)의 앞 토큰과 자동 매칭한다.
        # 한글이 섞인 일반 거래처명(예: "삼성전자")은 코드형이 아니므로 대상에서
        # 제외되어 기존 회사들의 매칭 방식에는 영향이 없다 (2026-09-08).
        if prev_balances:
            journal_token_index = {}
            for jv in journal_vendors:
                tok = _leading_token(jv)
                if tok and tok != jv and _is_code_like(tok):
                    journal_token_index.setdefault(tok, jv)
            if journal_token_index:
                merged_prev = {}
                for pv, bal in prev_balances.items():
                    canon = journal_token_index.get(pv, pv) if _is_code_like(pv) else pv
                    merged_prev[canon] = merged_prev.get(canon, 0) + bal
                prev_balances = merged_prev

        acct_map_j2p = {k[1]: v for k, v in vendor_mapping.items() if k[0] == acct_name}
        acct_map_p2j = {v: k[1] for k, v in vendor_mapping.items() if k[0] == acct_name}
        # 매핑된 전기 잔액은 분개장 거래처명 한 줄로 옮긴다 — 옮기지 않으면 분개장명 행(매핑으로
        # 잔액 조회)과 명세명 행(그대로 남음)에 같은 기초잔액이 두 번 나왔다(2026-12-15 sejoong
        # '㈜알엠테크'↔'(주)알엠테크' 매핑 시 발견, 매핑 파일은 sejoong에만 있음).
        for j_v, p_v in acct_map_j2p.items():
            if j_v in journal_vendors and j_v not in prev_balances and p_v in prev_balances:
                prev_balances[j_v] = prev_balances.pop(p_v)

        all_vendors = set(prev_balances.keys()) | set(journal_vendors.keys())
        rows = []
        matched_prev = set()
        matched_journal = set()

        for vendor in sorted(all_vendors):
            prev_bal = prev_balances.get(vendor, 0)
            prev_key = vendor
            if prev_bal == 0 and vendor in acct_map_j2p:
                prev_key = acct_map_j2p[vendor]
                prev_bal = prev_balances.get(prev_key, 0)

            jv = journal_vendors.get(vendor, None)
            journal_key = vendor
            if jv is None and vendor in acct_map_p2j:
                journal_key = acct_map_p2j[vendor]
                jv = journal_vendors.get(journal_key, None)
            if jv is None:
                jv = {'debit': 0, 'credit': 0}

            matched_prev.add(prev_key)
            matched_journal.add(journal_key)

            debit_sum = jv['debit']
            credit_sum = jv['credit']

            if is_asset:
                increase = debit_sum
                decrease = credit_sum
                ending = prev_bal + increase - decrease
                row = {
                    '계정명': acct_name, '거래처명': vendor,
                    '기초잔액': prev_bal, '당기증가': increase,
                    '당기감소': decrease, '기말잔액': ending,
                }
            else:
                increase = credit_sum
                decrease = debit_sum
                ending = prev_bal + increase - decrease
                row = {
                    '계정명': acct_name, '거래처명': vendor,
                    '기초잔액': prev_bal, '당기감소': decrease,
                    '당기증가': increase, '기말잔액': ending,
                }
            rows.append(row)

        # 관리번호형(차입금류, 현재 samdong) — 전기명세에 '관리번호' 열이 있고 이 계정 행의
        # 절반 이상이 '#번호'이며 그 번호가 전기명세 관리번호와 실제로 겹칠 때만 발동.
        # 그 외 회사/계정은 아래 기존 경로 그대로(결과 불변).
        if (rows and prev_loan_ids and _code_like_share(rows) >= 0.5
                and any(_leading_token(r['거래처명']) in prev_loan_ids for r in rows)):
            # 번호만 남기고 종류별(구매자금/일반대출)로 나눠 소계
            result_df = _restructure_loan_rows(rows, acct_name, kind_lookup)
            if not result_df.empty:
                sname = _safe_sheet(re.sub(r"[^가-힣a-zA-Z0-9]", "", acct_name)[:20])
                all_results[sname] = result_df
            continue

        if rows:
            result_df = pd.DataFrame(rows)
            amount_cols = [c for c in result_df.columns if c not in ('계정명', '거래처명')]
            result_df = result_df[result_df[amount_cols].abs().sum(axis=1) > 0]

            if not result_df.empty:
                result_df = result_df.sort_values('기말잔액', key=abs, ascending=False)
                total = {c: result_df[c].sum() for c in amount_cols}
                total['계정명'] = acct_name
                total['거래처명'] = '합  계'
                result_df = pd.concat(
                    [result_df, pd.DataFrame([total])], ignore_index=True)
                sname = _safe_sheet(
                    re.sub(r"[^가-힣a-zA-Z0-9]", "", acct_name)[:20])
                all_results[sname] = result_df

    return all_results or {'잔액증감분석': pd.DataFrame({'결과': ['분석 대상 없음']})}


# ── 21. 총계정원장 ────────────────────────────────────────────────────────────
def analyze_general_ledger(df: pd.DataFrame, params_list: list) -> dict:
    """계정별 월별 차변/대변 집계. 연도 2개 이상이면 연도 비교 형식(행=월, 열=연도)으로 출력.
    구분(자산/부채/매출액)은 시트명 접두어로 사용."""
    out, images = {}, []
    for p in params_list:
        acct  = _nv(p.get('계정과목', ''))
        gubun = _nv(p.get('구분', ''))
        if not acct: continue

        mask = _account_match_flexible(df[COL_ACCOUNT], acct)

        subset = df[mask].copy()
        if subset.empty:
            continue

        subset['YM']    = pd.to_datetime(subset[COL_DATE], errors='coerce').dt.strftime('%Y-%m')
        subset          = subset[subset['YM'].notna()]
        subset['Year']  = subset['YM'].str[:4]
        subset['Month'] = subset['YM'].str[5:7].astype(int)

        years = sorted(subset['Year'].unique())
        dr    = subset[subset[COL_DEBIT]  != 0]
        cr    = subset[subset[COL_CREDIT] != 0]

        if len(years) >= 2:
            da = dr.groupby(['Year', 'Month']).agg(
                차변합계=(COL_DEBIT, 'sum'), 차변건수=(COL_DEBIT, 'count')).reset_index()
            ca = cr.groupby(['Year', 'Month']).agg(
                대변합계=(COL_CREDIT, 'sum'), 대변건수=(COL_CREDIT, 'count')).reset_index()
            ym = pd.merge(da, ca, on=['Year', 'Month'], how='outer').fillna(0)

            result = pd.DataFrame({'Month': range(1, 13)})
            for year in years:
                yd = ym[ym['Year'] == year][
                    ['Month', '차변합계', '대변합계', '차변건수', '대변건수']
                ].rename(columns={c: f'{year}_{c}' for c in ['차변합계', '대변합계', '차변건수', '대변건수']})
                result = pd.merge(result, yd, on='Month', how='left').fillna(0)
            for year in years:
                result[f'{year}_차변건수'] = result[f'{year}_차변건수'].astype(int)
                result[f'{year}_대변건수'] = result[f'{year}_대변건수'].astype(int)
            if len(years) == 2:
                y0, y1 = years[0], years[1]
                result['증감_차변합계'] = result[f'{y1}_차변합계'] - result[f'{y0}_차변합계']
                result['증감_대변합계'] = result[f'{y1}_대변합계'] - result[f'{y0}_대변합계']
            result.insert(0, '월', result['Month'].apply(lambda x: f'{x}월'))
            result = result.drop(columns=['Month'])
        else:
            da = dr.groupby('YM').agg(차변합계=(COL_DEBIT, 'sum'), 차변건수=(COL_DEBIT, 'count')).reset_index()
            ca = cr.groupby('YM').agg(대변합계=(COL_CREDIT, 'sum'), 대변건수=(COL_CREDIT, 'count')).reset_index()
            merged = pd.merge(da, ca, on='YM', how='outer').fillna(0)
            # 데이터 없는 월도 표시: 해당 연도 12개월 스켈레톤에 left join
            year_val = years[0]
            all_ym = pd.DataFrame({'YM': [f'{year_val}-{m:02d}' for m in range(1, 13)]})
            result = pd.merge(all_ym, merged, on='YM', how='left').fillna(0)
            result['차변건수'] = result['차변건수'].astype(int)
            result['대변건수'] = result['대변건수'].astype(int)
            # 연도 비교 형식과 동일하게 금액 → 건수 순으로 정렬 (조서 매핑 편의)
            result = result[['YM', '차변합계', '대변합계', '차변건수', '대변건수']]
            result = result.rename(columns={'YM': '월'})

        total = {'월': '합  계'}
        for col in result.columns[1:]:
            total[col] = result[col].sum()
        result = pd.concat([result, pd.DataFrame([total])], ignore_index=True)

        prefix = f'{gubun}_' if gubun else ''
        sname  = _safe_sheet(f'{prefix}{re.sub(r"[^가-힣a-zA-Z0-9]", "", acct)[:18]}')
        out[sname] = result

        img = draw_general_ledger_chart(acct, result)
        if img: images.append((sname, img))

    if images: out['_general_ledger_images'] = images  # 특수 키: save_results에서 차트 삽입
    return out or {'총계정원장': pd.DataFrame({'결과': ['분석 대상 없음']})}


# ── 22. 은행조회서 완전성 ──────────────────────────────────────────────────────
_BANK_DEFAULT_ACCOUNTS = [
    '이자비용', '단기차입금', '장기차입금',
    '유동성장기부채', '유동성장기차입금',
    '전환사채', '유동성전환사채',
    '전환상환우선주', '유동성전환상환우선주',
]

_FI_PATTERN = re.compile(
    r'([\w가-힣()（）]*'
    r'(?:저축은행|저축|은행|금고|신협|조합|증권|캐피탈|카드|보험|파이낸스|크레딧|리스))'
)

# 계좌 별칭에 '은행' 표기 없이 약칭만 쓰이는 경우(예: "우리7396-주계좌", "하나B7404-주계좌",
# "국민6157-ONE KB", "기업(017)") 대응 — 거래처명 맨 앞의 은행 약칭을 정식명으로 매핑
# (2026-08-31 graphy 검토 중 발견: 위 _FI_PATTERN만으로는 이런 계좌명이 전혀 매칭되지 않아
#  은행조회서완전성 결과의 금융기관_조회서목록 시트 헤더에 해당 계정이 통째로 빠지는 문제)
_FI_BANK_ABBR = {
    '국민': '국민은행', '신한': '신한은행', '우리': '우리은행', '하나': '하나은행',
    '기업': '기업은행', '농협': '농협은행', '수협': '수협은행', '산업': '산업은행',
    '수출입': '수출입은행', '대구': '대구은행', '부산': '부산은행', '광주': '광주은행',
    '전북': '전북은행', '경남': '경남은행', '제주': '제주은행', '씨티': '씨티은행',
    'SC제일': 'SC제일은행', '카카오': '카카오뱅크', '케이뱅크': '케이뱅크', '토스': '토스뱅크',
    '새마을금고': '새마을금고',
    # 영문 그룹명이 앞에 붙는 표기(예: daesun "NH농협 남대문금융센터") — 2026-10-22 blue sky 발견
    'NH농협': '농협은행', 'KB국민': '국민은행', 'IBK기업': '기업은행', 'KEB하나': '하나은행',
    'KDB산업': '산업은행', 'BNK부산': '부산은행', 'BNK경남': '경남은행', 'DGB대구': '대구은행',
}
_FI_ABBR_PATTERN = re.compile(
    '^(' + '|'.join(sorted(_FI_BANK_ABBR, key=len, reverse=True)) + ')'
)


def _extract_fi(client_name: str) -> str:
    name = str(client_name).strip()
    if not name or name.lower() in ('nan', 'none', ''):
        return ''
    m = _FI_PATTERN.search(name)
    if m:
        return m.group(1)
    m = _FI_ABBR_PATTERN.match(name)
    if m:
        return _FI_BANK_ABBR[m.group(1)]
    # 약칭 글자 사이에 공백이 낀 거래처명(예: live_pure "농    협232") 대응 — 위에서 못 찾은
    # 경우에만 공백을 전부 제거하고 재시도 (기존에 잡히던 거래처 결과는 그대로 유지, 2026-10-15)
    compact = re.sub(r'\s+', '', name)
    if compact != name:
        return _extract_fi(compact)
    return ''


def analyze_bank_confirmation(df: pd.DataFrame, params_list: list) -> dict:
    """22. 은행조회서 완전성: 차입금/이자비용 등 관련 계정 상세내역 + 금융기관 요약."""
    # 파라미터 시트에 계정 목록이 있으면 사용, 없으면 기본값
    account_list = [
        _nv(p.get('계정과목', '') or p.get('계정명', '') or p.get('계정', ''))
        for p in params_list
    ]
    account_list = [a for a in account_list if a]
    if not account_list:
        account_list = list(_BANK_DEFAULT_ACCOUNTS)

    all_rows = []
    for acct in account_list:
        mask = df[COL_ACCOUNT].astype(str).str.contains(acct, na=False, regex=False)
        sub = df[mask].copy()
        if sub.empty:
            continue
        sub.insert(0, '조회계정', acct)
        all_rows.append(sub)

    if not all_rows:
        return {'전체내역': pd.DataFrame({'안내': ['해당 계정의 전표 내역이 없습니다.']})}

    combined = pd.concat(all_rows, ignore_index=True)

    # 금융기관명 추출 (거래처명 바로 뒤에 컬럼 삽입). 회사별 전용 전처리(preprocess.py)가
    # FI_SOURCE_COL(금융기관명_원본)을 채워뒀으면 그걸 우선 사용 — samdong처럼 거래처명
    # (관리항목1)에 계좌번호만 있고 실제 금융기관명은 다른 관리항목 슬롯(관리항목2 등)에
    # 있는 회사 전용 (2026-09-07 blue sky 확인). 없으면 기존처럼 거래처명에서 추출.
    fi_source = FI_SOURCE_COL if FI_SOURCE_COL in combined.columns else COL_CLIENT
    if fi_source in combined.columns:
        combined['금융기관명'] = combined[fi_source].apply(_extract_fi)
    else:
        combined['금융기관명'] = ''

    priority = ['조회계정']
    if '구분' in combined.columns: priority.append('구분')
    for c in [COL_DATE, COL_JOURNAL_ID, COL_ACCOUNT, COL_DEBIT, COL_CREDIT, COL_CLIENT]:
        if c in combined.columns: priority.append(c)
    priority.append('금융기관명')
    if COL_DESC in combined.columns: priority.append(COL_DESC)
    other = [c for c in combined.columns if c not in priority]
    combined = combined[priority + other]

    acct_order = {a: i for i, a in enumerate(account_list)}
    combined['_sort'] = combined['조회계정'].map(acct_order).fillna(999)
    sort_cols = ['_sort', COL_DATE] if COL_DATE in combined.columns else ['_sort']
    combined = combined.sort_values(sort_cols).drop(columns=['_sort'])

    results = {'전체내역': combined}

    # 금융기관별 요약 피벗
    has_fi = combined[combined['금융기관명'].astype(str).str.strip() != '']
    if not has_fi.empty and COL_CLIENT in has_fi.columns:
        pivot = has_fi.groupby(['금융기관명', '조회계정']).size().unstack(fill_value=0)
        acct_cols = [a for a in account_list if a in pivot.columns]
        pivot = pivot.reindex(columns=acct_cols, fill_value=0)
        try:
            pivot_mark = pivot.map(lambda x: '○' if x > 0 else '-')
        except AttributeError:
            pivot_mark = pivot.applymap(lambda x: '○' if x > 0 else '-')

        raw_clients = (
            has_fi.groupby('금융기관명')[COL_CLIENT]
            .apply(lambda s: ', '.join(sorted(s.dropna().astype(str).unique())))
            .rename('거래처명(원본)')
        )
        agg_kw = {'전표건수': ('조회계정', 'count')}
        if COL_DEBIT  in has_fi.columns: agg_kw['차변합계'] = (COL_DEBIT,  'sum')
        if COL_CREDIT in has_fi.columns: agg_kw['대변합계'] = (COL_CREDIT, 'sum')
        totals = has_fi.groupby('금융기관명').agg(**agg_kw)

        summary = pivot_mark.join(raw_clients).join(totals).reset_index()
        summary.insert(1, '조회서발송', 'Y')
        results['금융기관별목록'] = summary

    return results



# ── 23. 계정별 상세거래내역 ──────────────────────────────────────────────────

def analyze_account_transaction_detail(df: pd.DataFrame, params_list: list) -> dict:
    """23. 계정별 상세거래내역: 계정과목별 건별 전표 내역 추출 (차변/대변/both 선택)."""
    targets = []
    for p in params_list:
        acct = _nv(p.get('계정과목', p.get('계정명', '')))
        col_f = _nv(p.get('금액 유형', p.get('금액유형', p.get('차대구분', ''))),
                    blank_vals=('nan', 'none', ''))
        # 표시방식(2026-10-16 blue sky 요청): '분리'면 차변 거래와 대변 거래를 각각
        # 별도 시트(계정명_차 / 계정명_대)로, 빈칸·'통합'이면 기존처럼 한 시트에 한 행씩
        # 헤더에 "표시방식(분리/통합)"처럼 안내를 덧붙여도 인식되도록 부분일치로 찾음
        disp_key = next((k for k in p.keys() if '표시방식' in str(k)), None)
        split = bool(disp_key) and \
            '분리' in _nv(str(p.get(disp_key, '')), blank_vals=('nan', 'none', ''))
        if acct:
            targets.append((acct, col_f, split))

    if not targets:
        return {'계정별상세내역': pd.DataFrame({'안내': ['파라미터에 계정과목이 없습니다.']})}

    all_results = {}
    def _put(name, frame):
        sheet_name, suffix = name, 2
        while sheet_name in all_results:
            sheet_name = f'{name[:28]}_{suffix}'
            suffix += 1
        all_results[sheet_name] = frame.reset_index(drop=True)

    target_norms = {_normalize_account_for_match(a) for a, _, _ in targets}
    for acct_name, col_f, split in targets:
        mask = _account_match_flexible(df[COL_ACCOUNT], acct_name)
        sub = df[mask].copy()

        if sub.empty:
            continue

        # 유사매칭(양방향 부분문자열)이 같은 목록의 '다른 대상 계정'을 물어온 경우 제외 —
        # daeil '장기미지급금'은 당기 거래가 없어 목록에 따로 있는 '미지급금'으로 대체됐었다
        # (2026-12-10). 요청 계정과 정규화 이름이 다르고, 걸린 계정이 전부 다른 대상이면 버린다.
        norm_req = _normalize_account_for_match(acct_name)
        hit_norms = set(sub[COL_ACCOUNT].fillna('').astype(str).map(_normalize_account_for_match))
        if norm_req not in hit_norms and hit_norms and hit_norms <= (target_norms - {norm_req}):
            print(f'    [23] "{acct_name}" 해당 기간 거래 없음 — 다른 대상 계정'
                  f'({sorted(sub[COL_ACCOUNT].astype(str).unique())})으로의 유사매칭 제외')
            continue

        # 차변/대변 필터
        col_f_norm = col_f.replace(' ', '')
        if col_f_norm in ('차변', '차변만'):
            sub = sub[sub[COL_DEBIT] != 0]
        elif col_f_norm in ('대변', '대변만'):
            sub = sub[sub[COL_CREDIT] != 0]
        # 'both'(표기 통일 전 '차변대변모두'도 동일 처리) 또는 공백이면 전체 유지

        if sub.empty:
            continue

        # 날짜순 정렬
        if COL_DATE in sub.columns:
            sub = sub.sort_values(COL_DATE)

        # 시트명: 계정명_차/대/both
        col_f_label = '차' if col_f_norm in ('차변', '차변만') \
                      else '대' if col_f_norm in ('대변', '대변만') \
                      else 'both'
        acct_short = re.sub(r'[^가-힣a-zA-Z0-9]', '', acct_name)[:12]

        if split:
            # 차변 표에는 대변 금액 열을, 대변 표에는 차변 금액 열을 뺀다
            if col_f_label in ('차', 'both'):
                dr = sub[sub[COL_DEBIT] != 0].drop(columns=[COL_CREDIT], errors='ignore')
                if not dr.empty: _put(_safe_sheet(f'{acct_short}_차'), dr)
            if col_f_label in ('대', 'both'):
                cr = sub[sub[COL_CREDIT] != 0].drop(columns=[COL_DEBIT], errors='ignore')
                if not cr.empty: _put(_safe_sheet(f'{acct_short}_대'), cr)
        else:
            _put(_safe_sheet(f'{acct_short}_{col_f_label}'), sub)

    if not all_results:
        return {'계정별상세내역': pd.DataFrame({'안내': ['해당 계정의 전표 내역이 없습니다.']})}

    return all_results




# -- 24. 리스완전성검토
_LEASE_FILTER_MOD = None

def _load_lease_filter():
    global _LEASE_FILTER_MOD
    if _LEASE_FILTER_MOD is not None:
        return _LEASE_FILTER_MOD
    try:
        import importlib.util as _ilu
        lf_path = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                               '..', 'account_analyzer', 'lease_analyzer', 'lease_filter.py')
        spec = _ilu.spec_from_file_location('lease_filter', lf_path)
        mod = _ilu.module_from_spec(spec)
        spec.loader.exec_module(mod)
        _LEASE_FILTER_MOD = mod
        return mod
    except Exception as e:
        print(f'    [경고] lease_filter 로드 실패: {e}')
        return None


_DEFAULT_LEASE_ACCOUNTS = ['임차료', '지급수수료', '차량유지비', '건물관리비', '렌탈']


def analyze_lease_completeness(df, params_list):
    """24. 리스완전성검토: K-IFRS 1116 리스 인식 대상 거래 완전성 검토."""
    lf = _load_lease_filter()
    if lf is None:
        return {'리스후보목록': pd.DataFrame({'안내': ['lease_filter 모듈 로드 실패']})}
    target_accounts = [_nv(p.get('계정과목', '')) for p in params_list
                       if _nv(p.get('계정과목', ''))]
    if not target_accounts:
        target_accounts = _DEFAULT_LEASE_ACCOUNTS
    mask = pd.Series(False, index=df.index)
    for acct in target_accounts:
        mask |= _account_match_flexible(df[COL_ACCOUNT], acct)
    sub = df[mask].copy()
    if sub.empty:
        return {'리스후보목록': pd.DataFrame({'안내': ['해당 계정의 데이터가 없습니다.']})}
    col_map = {}
    if COL_ACCOUNT != '계정과목': col_map[COL_ACCOUNT] = '계정과목'
    if COL_CLIENT  != '거래처'  : col_map[COL_CLIENT]  = '거래처'
    if COL_DESC    != '적요'    : col_map[COL_DESC]    = '적요'
    if COL_DEBIT   != '차변'    : col_map[COL_DEBIT]   = '차변'
    if col_map:
        # 거래처(코드)처럼 rename 대상과 같은 이름의 컬럼이 이미 있으면 제거 후 rename
        sub = sub.drop(columns=[v for v in col_map.values() if v in sub.columns], errors='ignore')
        sub = sub.rename(columns=col_map)
    sub = lf.preprocess(sub)
    result_df = lf.aggregate(sub)
    return {'리스후보목록': result_df}


# ── 25. 손익항목 월별 추이 ────────────────────────────────────────────────────
_PL_CATEGORIES = ['매출', '매출원가', '판관비', '제조원가', '영업외수익', '영업외비용']
_PL_NATURAL_SIDE = {'매출': '대변', '영업외수익': '대변',
                    '매출원가': '차변', '판관비': '차변', '제조원가': '차변', '영업외비용': '차변'}

def analyze_pl_comparison(df: pd.DataFrame, params_list: list) -> dict:
    """25. 손익항목 월별 추이 (손익구분별 시트, 계정마다 당기/전기/증감 행 — 분석대상 따라)
    task_list 파라미터: 계정과목 / 구분(차변·대변·both) / 손익구분(매출·매출원가·판관비·
        제조원가·영업외수익·영업외비용) / 실행여부 / 관리단위(선택) / 비용구분(선택)
    결과: 손익구분마다 시트 1개(행=계정명, 열=1월~12월+합계)로 정리.
    손익구분을 안 적으면 구분(차변/대변)으로 매출·판관비만 추정해 채움 — 매출원가/
    제조원가/영업외수익/영업외비용으로 분류하려면 손익구분 값을 직접 적어야 함.
    (회사에 따라 계정 자체가 판관비/제조원가로 명확히 구분되면 손익구분에 각각 직접
    적어 별도 시트로 뽑으면 되고, samdong처럼 계정만으로는 판관/제조가 갈리지 않는
    회사는 손익구분에 일괄 '판관비'만 적고 아래 비용구분(Y) 옵션으로 원장의 실제
    판관/제조 값을 반영해 같은 시트 안에서 행을 나누는 쪽을 쓴다. 2026-09-07 blue sky
    피드백 — 처음엔 판관비/제조원가를 하나로 통합했다가, 계정 자체로 구분되는 회사가
    있어 다시 별도 카테고리로 되돌림.)
    (2026-08-31: 기존엔 계정 1개당 시트 1개(전기/당기 비교)였는데, 계정이 많은 회사는
    시트가 수십 개로 늘어나 보기 불편하다는 요청으로 손익구분별 1개 시트·월별 매트릭스로 변경)
    관리단위/비용구분(선택, samdong 등 원장에 '전표관리단위'(본사/2공장 등)·'비용구분'
    (판관/제조 등) 컬럼이 있는 회사 전용): Y로 지정한 계정은 월별 금액을 해당 컬럼별로
    나눈 행을 함께 추출 (계정별 개별 지정, 둘 다 Y면 두 컬럼 조합별로 나눔, 없으면
    기존과 동일하게 단위 구분 없이 1행).
    """
    UNIT_COL = '전표관리단위'
    COST_COL = '비용구분'
    targets = []
    for p in params_list:
        acct = _nv(p.get('계정과목', ''))
        if not acct:
            continue
        direction = (_nv(p.get('구분', p.get('금액열', '')), blank_vals=('nan', 'none', ''))
                     or '대변')
        if direction not in ('차변', '대변', 'both'):
            direction = '대변'
        cat = _nv(p.get('손익구분', ''))
        if cat not in _PL_CATEGORIES:
            cat = '매출' if direction == '대변' else '판관비'
        unit_key = next((k for k in p.keys() if '관리단위' in str(k)), None)
        split_unit = bool(unit_key) and \
            _nv(str(p.get(unit_key, '')), blank_vals=('nan','none','')).strip().upper() in ('Y', 'O', 'TRUE')
        cost_key = next((k for k in p.keys() if '비용구분' in str(k)), None)
        split_cost = bool(cost_key) and \
            _nv(str(p.get(cost_key, '')), blank_vals=('nan','none','')).strip().upper() in ('Y', 'O', 'TRUE')
        targets.append((acct, direction, cat, split_unit, split_cost))

    if not targets:
        return {'손익월별분석': pd.DataFrame({'안내': ['계정과목 파라미터가 없습니다.']})}

    # 기간 구분: 분석대상이 전체면 당기·전기 행을 나란히 + 증감 행, 당기/전기 단독이면 그 기간만
    # (2026-11-03 blue sky 요청 — 분석대상 '전체'인데 당기만 나와 헤더와 표가 안 맞았음)
    data = df
    if '구분' in data.columns:
        present = set(data['구분'].dropna().astype(str))
        periods = [p for p in ('당기', '전기') if p in present]
        data = data[data['구분'].isin(periods)]
    else:
        periods = ['당기']
    has_unit_col = UNIT_COL in data.columns
    has_cost_col = COST_COL in data.columns

    out = {}
    for cat in _PL_CATEGORIES:
        cat_targets = [(a, d, u, c) for a, d, cc, u, c in targets if cc == cat]
        if not cat_targets:
            continue
        rows = []
        for acct_name, direction, split_unit, split_cost in cat_targets:
            mask = _account_match_flexible(data[COL_ACCOUNT], acct_name, allow_reverse=False)
            sub = data[mask].copy()
            if sub.empty:
                continue
            if direction == '차변':
                sub['_amt'] = sub[COL_DEBIT].fillna(0)
            elif direction == '대변':
                sub['_amt'] = sub[COL_CREDIT].fillna(0)
            else:
                sub['_amt'] = sub[COL_DEBIT].fillna(0) + sub[COL_CREDIT].fillna(0)
            # 손익구분의 본래 방향(수익=대변, 비용=차변)과 반대로 지정한 계정은 차감 성격이라
            # (-)로 표시 — 예: 매출할인 차변·손익구분 매출 (2026-11-13 blue sky 요청)
            if direction in ('차변', '대변') and direction != _PL_NATURAL_SIDE[cat]:
                sub['_amt'] = -sub['_amt']
            sub['_month'] = pd.to_datetime(sub[COL_DATE], errors='coerce').dt.month

            extra_cols = []
            if split_unit and has_unit_col:
                sub[UNIT_COL] = sub[UNIT_COL].astype(str).str.strip()
                extra_cols.append(UNIT_COL)
            if split_cost and has_cost_col:
                sub[COST_COL] = sub[COST_COL].astype(str).str.strip()
                extra_cols.append(COST_COL)

            sub['_period'] = sub['구분'].astype(str) if '구분' in sub.columns else '당기'
            grouped = sub.groupby(extra_cols + ['_period', '_month'])['_amt'].sum()
            if extra_cols:
                combos = [tuple(r) for r in
                          sub[extra_cols].drop_duplicates().itertuples(index=False)]
            else:
                combos = [()]
            months = [f'{m}월' for m in range(1, 13)] + ['합계']
            for key_prefix in combos:
                base = {'계정명': acct_name}
                for c, v in zip(extra_cols, key_prefix):
                    base[c] = v
                period_rows = {}
                for per in periods:
                    row = dict(base, 구분=per)
                    for m in range(1, 13):
                        row[f'{m}월'] = grouped.get(key_prefix + (per, m), 0)
                    row['합계'] = sum(row[f'{m}월'] for m in range(1, 13))
                    period_rows[per] = row
                    rows.append(row)
                if len(periods) == 2:
                    cur_r, prev_r = period_rows['당기'], period_rows['전기']
                    row = dict(base, 구분='증감')
                    for k in months:
                        row[k] = cur_r[k] - prev_r[k]
                    rows.append(row)
        if rows:
            # 비용구분(판관/제조)이 섞인 시트는 판관 → 제조 순으로 묶어서 정렬
            # (2026-09-07 blue sky 요청 — 계정별로 판관/제조가 번갈아 나와 보기 불편함).
            # 안정정렬이라 같은 구분 안에서는 원래(입력) 순서가 그대로 유지된다.
            _cost_order = {'판관': 0, '제조': 1}
            rows.sort(key=lambda r: _cost_order.get(str(r.get(COST_COL, '')).strip(), 2))
            out[_safe_sheet(cat)] = pd.DataFrame(rows)

    return out or {'손익월별분석': pd.DataFrame({'결과': ['손익구분에 해당하는 계정 데이터 없음']})}


# ── 28. 채권채무조회서 발송대상 표본 선정 ─────────────────────────────────────
# 2026-11-28 blue sky 요청. 모집단 = 계정별 '거래처별 기말잔액'.
#   · data/confirmation 폴더에 회사가 낸 거래처별 잔액명세(전기 계정별_거래처별명세와 같은
#     형식: 계정별 시트 또는 계정명/거래처명/잔액 한 시트)가 있으면 그것이 모집단이고,
#     전기명세+당기 분개장 롤포워드(20번 로직)가 되면 거래처별로 대사한다.
#   · 명세가 없으면 롤포워드 결과를 모집단으로 쓴다.
# 선정: 개별유의금액 이상 전수 → 나머지는 계정별로 MUS(기본)/금액상위/무작위/체계적
#       (15번 _sampling_select·_sampling_mus_size 재사용).
#       채무는 잔액 기준 표본에 더해, 잔액이 작아도 당기 거래액(대변 발생액)이 큰
#       거래처를 '완전성 추가선정'으로 함께 뽑는다(2026-11-28 blue sky 요청 — 과소계상 위험).
#       단 기말잔액 0원 거래처는 추가선정에서도 제외(같은 날 blue sky 요청).
#       거래액상위건수(기본 10, 0이면 끔)·거래액기준금액(이상 전부)으로 지정.
# 결과: 표본설계(모집단·산정기준·선정수·추출방법 문서화) / 발송대상 / 거래처별발송목록 /
#       모집단_{계정}(전체 거래처와 선정·제외 사유).
_CONF_DIR_NAME = 'confirmation'
_CONF_LIAB_KEYWORDS = ('매입', '미지급', '선수', '예수', '차입', '보증금(부채)', '부채')
_CONF_COMPLETENESS_DEFAULT_N = 10   # 채무 완전성 추가선정 기본 건수
_CONF_TRACK_COLS = ['발송일', '회신일', '회신금액', '차이', '차이조정내역', '대체적절차', '비고']
_CONF_METHOD_DESC = {
    'MUS': '금액단위표본추출(MUS) — 잔액이 클수록 뽑힐 확률이 높음. 모집단을 거래처명 순으로 '
           '나열해 잔액을 누적하고, 시작점(난수)부터 표본구간마다 걸리는 거래처를 선정',
    '금액상위': '잔액 큰 순으로 선정 (목표커버리지가 있으면 그 비율을 채울 때까지)',
    '무작위': '거래처 단위 단순무작위 추출 (난수 시드 고정)',
    '체계적': '거래처명 순 나열 후 일정 간격(모집단 건수 ÷ 표본수)마다 선정, 시작점은 난수',
}


def _conf_kind(acct: str, raw: str) -> tuple:
    """구분 입력값 → ('채권'|'채무', 추정여부)."""
    v = (raw or '').strip()
    if v in ('채권', '자산', '차변'):
        return '채권', False
    if v in ('채무', '부채', '대변'):
        return '채무', False
    return ('채무' if any(k in acct for k in _CONF_LIAB_KEYWORDS) else '채권'), True


def _conf_balance_file():
    """data/confirmation 폴더의 회사제출 거래처별 잔액명세 (첫 번째 엑셀). 없으면 None."""
    if not _COMPANY_DIR:
        return None
    d = os.path.join(_COMPANY_DIR, 'data', _CONF_DIR_NAME)
    if not os.path.isdir(d):
        return None
    files = sorted(f for f in os.listdir(d)
                   if f.lower().endswith(('.xlsx', '.xls')) and not f.startswith('~$'))
    return os.path.join(d, files[0]) if files else None


def _conf_rollforward(df: pd.DataFrame, acct: str, kind: str) -> tuple:
    """20번(잔액증감분석) 로직으로 거래처별 기말잔액 계산. ({거래처: 잔액} 또는 None, 설명)."""
    prev_file = _find_prev_detail_file(os.path.join(_COMPANY_DIR or '', 'data', 'previous'))
    if not prev_file:
        return None, '전기 거래처별명세 없음(data/previous) — 분개장 롤포워드 불가'
    has_prev = bool(_find_prev_account_balances(pd.ExcelFile(prev_file), acct))
    res = analyze_balance_movement(df, [{'계정명': acct, '구분': '자산' if kind == '채권' else '부채'}])
    tbl = next((v for v in res.values() if isinstance(v, pd.DataFrame)
                and {'거래처명', '기말잔액'} <= set(v.columns)), None)
    if tbl is None:
        return None, '분개장 롤포워드 결과 없음 (계정명 확인)'
    tbl = tbl[tbl['거래처명'].astype(str).str.replace(' ', '') != '합계']
    bal = tbl.groupby('거래처명')['기말잔액'].sum().to_dict()
    note = f'전기명세({os.path.basename(prev_file)}) 기초잔액 + 당기 분개장 증감'
    if not has_prev:
        note += ' — ⚠ 전기명세에 이 계정이 없어 기초잔액을 0으로 계산함(확인 필요)'
    return bal, note


def _conf_period_credit(df: pd.DataFrame, acct: str) -> dict:
    """계정의 거래처별 당기 대변 발생액(채무 증가 = 매입 등 기중 거래액). 20번과 같은 계정 매칭."""
    if COL_CLIENT not in df.columns:
        return {}
    mask = _account_match_flexible(df[COL_ACCOUNT], acct)
    if '이자' not in acct and not _account_match_exact(df[COL_ACCOUNT], acct).any():
        mask = mask & ~df[COL_ACCOUNT].astype(str).str.contains('이자', na=False)
    if COL_OPENING_TRANSFER in df.columns:
        mask = mask & ~df[COL_OPENING_TRANSFER].fillna(False).astype(bool)
    sub = df[mask]
    amt = pd.to_numeric(sub[COL_CREDIT], errors='coerce').fillna(0)
    vend = sub[COL_CLIENT].fillna('').astype(str).str.strip()
    g = amt.groupby(vend).sum()
    return {k: float(v) for k, v in g.items() if k and k != 'nan' and v > 0}


def _conf_completeness(pop: pd.DataFrame, reasons: dict, p: dict) -> tuple:
    """채무 완전성 추가선정: 잔액 표본에 없는 거래처 중 당기거래액 큰 곳(기말잔액 0원 거래처 제외).
    반환: (추가 사유 dict, 기준 문구)"""
    top_n = max(int(_ai_param_num(p.get('거래액상위건수'), _CONF_COMPLETENESS_DEFAULT_N)), 0)
    thr = _sampling_param_amount(p.get('거래액기준금액'))
    cand = pop[(pop['당기거래액'] > 0) & ~pop.index.isin(list(reasons))
               & (pop['분류'] != '제외: 거래처 미지정')
               & (pop['기말잔액'].round(0) != 0)].sort_values('당기거래액', ascending=False)
    add = {}
    if thr:
        for i in cand.index[cand['당기거래액'] >= thr]:
            add[i] = f'완전성: 당기거래액 {pop.at[i, "당기거래액"]:,.0f}원 ≥ 기준 {thr:,.0f}원'
    for rank, i in enumerate([i for i in cand.index if i not in add][:top_n], start=1):
        add[i] = f'완전성: 당기거래액 상위 {rank}위({pop.at[i, "당기거래액"]:,.0f}원)'
    parts = []
    if thr:
        parts.append(f'당기거래액 {thr:,.0f}원 이상 전부')
    if top_n:
        parts.append(f'그 밖의 거래처 중 당기거래액 상위 {top_n}건'
                     + ('' if _nv(str(p.get('거래액상위건수', ''))) else ' (거래액상위건수 미입력 → 기본값)'))
    return add, ' + '.join(parts) or '추가선정 안 함 (거래액상위건수 0)'


def _conf_select(elig: pd.DataFrame, p: dict, method: str) -> tuple:
    """elig(거래처명 순, '_amt' 포함)에서 표본 선정.
    반환: (사유 dict{index: 사유}, 개별유의 건수, 방법추출 건수, 산정근거 문구, 추출조건 dict, MUS정보)"""
    reasons = {}
    key_amt = _sampling_param_amount(p.get('개별유의금액'))
    if key_amt:
        for i in elig.index[elig['_amt'] >= key_amt]:
            reasons[i] = f'개별유의금액 이상 전수({key_amt:,.0f}원↑)'
    key_n = len(reasons)
    rest = elig.drop(index=list(reasons))
    mus_info, extra = None, {}

    cover = _ai_param_num(p.get('목표커버리지'), None)
    cover = cover / 100 if cover is not None and cover > 1 else cover
    use_table = _nv(str(p.get('통계표사용', ''))).upper() in ('Y', 'O', 'TRUE')
    if use_table:
        conf = _ai_param_num(p.get('신뢰수준'), 0.95)
        conf = conf / 100 if conf > 1 else conf
        tm = _sampling_param_amount(p.get('허용왜곡표시'))
        em = _sampling_param_amount(p.get('예상왜곡표시')) or 0.0
        if not tm:
            raise ValueError('통계표사용=Y인데 허용왜곡표시가 비어 있음 '
                             '(허용왜곡표시를 넣거나, 표본크기를 직접 정하려면 통계표사용=N)')
        n, basis, mus_info = _sampling_mus_size(float(rest['_amt'].sum()), conf, tm, em)
    elif method == '금액상위' and cover:
        total = float(elig['_amt'].sum())
        covered = float(elig.loc[list(reasons), '_amt'].sum())
        n = 0
        for amt in rest['_amt'].sort_values(ascending=False):
            if total and covered / total >= cover:
                break
            covered += amt
            n += 1
        basis = (f'목표커버리지 {cover:.0%}: 잔액 큰 순으로 누적해 추출모집단 잔액의 {cover:.0%} 이상이 '
                 f'될 때까지 선정 → {n}건 (개별유의 전수분 {key_n}건도 커버리지에 포함해 계산)')
    else:
        n = int(_ai_param_num(p.get('샘플크기'), _SAMPLING_DEFAULT_SIZE))
        basis = f'입력값 {n}건' + ('' if _nv(str(p.get('샘플크기', ''))) else ' (샘플크기 미입력 → 기본값)')

    rng = np.random.default_rng(_SAMPLING_SEED)
    idx, why, extra = _sampling_select(rest, n, method, rng)
    reasons.update(why)
    return reasons, key_n, len(idx), basis, extra, mus_info, key_amt, n


def analyze_confirmation_sampling(df: pd.DataFrame, params_list: list) -> dict:
    """28. 채권채무조회서 발송대상 표본 선정 + 표본설계 문서화."""
    rows = [p for p in params_list if _nv(p.get('계정과목', '') or p.get('계정명', ''))]
    if not rows:
        return {'표본설계': pd.DataFrame({'안내': [
            '28_채권채무조회서 시트에 계정과목·구분(채권/채무)을 적고 실행여부를 Y로 두세요.']})}

    bal_file = _conf_balance_file()
    bal_xl = pd.ExcelFile(bal_file) if bal_file else None
    dates = pd.to_datetime(df[COL_DATE], errors='coerce') if COL_DATE in df.columns else pd.Series(dtype='datetime64[ns]')
    base = dates.max()
    base_txt = f'{base:%Y-%m-%d}' if pd.notna(base) else '(분개장 일자 없음)'

    doc = [('[공통]', '', ''),
           ('조회 기준일', base_txt, '분석 대상 분개장의 마지막 전표일자(분석목록 기준월 반영)'),
           ('모집단 자료', os.path.basename(bal_file) if bal_file else '회사제출 잔액명세 없음',
            f'data/{_CONF_DIR_NAME} 폴더 — 있으면 명세가 모집단, 없으면 분개장 롤포워드가 모집단'),
           ('난수 시드', _SAMPLING_SEED, '같은 입력이면 재실행해도 같은 표본 (조서 재현성)'),
           ('', '', '')]
    out, fmt, send, pops = {}, {}, [], {}
    seq = {'채권': 0, '채무': 0}
    mus_used = False

    for p in rows:
        acct = _nv(p.get('계정과목', '') or p.get('계정명', ''))
        kind, guessed = _conf_kind(acct, _nv(str(p.get('구분', ''))))
        method = _nv(p.get('샘플링방법', '')) or 'MUS'
        method = next((m for m in _SAMPLING_METHODS if m.upper() == method.upper()), method)
        head = f'[{acct} — {kind}{" (구분 미입력 → 계정명으로 추정)" if guessed else ""}]'
        if method not in _SAMPLING_METHODS:
            doc += [(head, '', ''), ('오류', f'샘플링방법 "{method}" — {"/".join(_SAMPLING_METHODS)} 중 선택', ''),
                    ('', '', '')]
            continue

        stmt = _find_prev_account_balances(bal_xl, acct) if bal_xl is not None else {}
        rf, rf_note = _conf_rollforward(df, acct, kind)
        if stmt:
            src = f'회사제출 잔액명세 ({os.path.basename(bal_file)})'
            bal = stmt
        elif rf is not None:
            src, bal = f'분개장 롤포워드: {rf_note}', rf
        else:
            msg = (f'모집단 없음 — 잔액명세에 계정 없음 / {rf_note}' if bal_xl is not None
                   else f'모집단 없음 — {rf_note}. data/{_CONF_DIR_NAME}에 거래처별 잔액명세를 넣으세요')
            doc += [(head, '', ''), ('오류', msg, ''), ('', '', '')]
            print(f'    [채권채무조회서] {acct}: {msg}', flush=True)
            continue

        pop = pd.DataFrame({'거래처명': list(bal), '기말잔액': [float(v) for v in bal.values()]})
        recon = None
        if stmt and rf is not None:
            pop['분개장계산잔액'] = pop['거래처명'].map(rf).fillna(0.0)
            only_rf = {k: v for k, v in rf.items() if k not in stmt and round(v, 0) != 0}
            if only_rf:
                pop = pd.concat([pop, pd.DataFrame({'거래처명': list(only_rf), '기말잔액': 0.0,
                                                    '분개장계산잔액': list(only_rf.values())})],
                                ignore_index=True)
            pop['차이'] = pop['기말잔액'] - pop['분개장계산잔액']
            diff_n = int((pop['차이'].round(0) != 0).sum())
            recon = (float(pop['기말잔액'].sum()), float(pop['분개장계산잔액'].sum()), diff_n)

        # 채무: 거래처별 당기거래액. 잔액 모집단에 없는 거래 거래처도 잔액 0으로 넣는다
        # (추가선정 대상은 아니고, 당기거래액 모집단·커버리지 계산을 빠짐없이 하기 위함)
        credit = _conf_period_credit(df, acct) if kind == '채무' else {}
        if credit:
            known = set(pop['거래처명'])
            missing = [v for v in credit if v not in known]
            if missing:
                extra_rows = pd.DataFrame({'거래처명': missing, '기말잔액': 0.0})
                for c in ('분개장계산잔액', '차이'):
                    if c in pop.columns:
                        extra_rows[c] = 0.0
                pop = pd.concat([pop, extra_rows], ignore_index=True)
            pop['당기거래액'] = pop['거래처명'].map(credit).fillna(0.0)

        name = pop['거래처명'].astype(str).str.strip()
        amt = pop['기말잔액']
        min_amt = _sampling_param_amount(p.get('소액제외기준'))
        status = pd.Series('표본추출 모집단', index=pop.index)
        status[name.isin(['', '(거래처미지정)', 'nan'])] = '제외: 거래처 미지정'
        status[(status == '표본추출 모집단') & (amt.round(0) == 0)] = '제외: 잔액 0'
        status[(status == '표본추출 모집단') & (amt < 0)] = '제외: (-)잔액 — 별도 검토'
        if min_amt:
            status[(status == '표본추출 모집단') & (amt < min_amt)] = f'제외: 소액({min_amt:,.0f}원 미만)'
        pop['분류'] = status

        elig = pop[status == '표본추출 모집단'].copy()
        elig['_amt'] = elig['기말잔액']
        elig = elig.sort_values('거래처명', kind='stable')
        try:
            reasons, key_n, meth_n, basis, extra, mus_info, key_amt, n = _conf_select(elig, p, method)
        except ValueError as e:
            doc += [(head, '', ''), ('오류', str(e), ''), ('', '', '')]
            continue
        mus_used |= mus_info is not None
        comp, comp_basis = {}, ''
        if kind == '채무' and '당기거래액' in pop.columns:
            comp, comp_basis = _conf_completeness(pop, reasons, p)
            reasons.update(comp)

        pop['선정사유'] = pop.index.map(lambda i: reasons.get(i, ''))
        pop['조회번호'] = ''
        sel = pop.loc[[i for i in pop.index if i in reasons]].copy()
        sel['_comp'] = sel.index.isin(list(comp))
        sel = sel.sort_values(['_comp', '기말잔액'], ascending=[True, False])
        for i in sel.index:
            seq[kind] += 1
            pop.at[i, '조회번호'] = f'{kind}-{seq[kind]:03d}'
            send.append({'조회번호': pop.at[i, '조회번호'], '구분': kind, '계정명': acct,
                         '거래처명': pop.at[i, '거래처명'], '기말잔액': pop.at[i, '기말잔액'],
                         '당기거래액': pop.at[i, '당기거래액'] if '당기거래액' in pop.columns else None,
                         '선정사유': reasons[i]})
        pops.setdefault(acct, {}).update(dict(zip(pop['거래처명'], pop['기말잔액'])))

        # ── 문서화 블록 ──
        def _cnt(mask):
            return f"{int(mask.sum()):,}건 / {pop.loc[mask, '기말잔액'].sum():,.0f}원"
        total_n, total_amt = len(pop), float(pop['기말잔액'].sum())
        elig_amt = float(elig['_amt'].sum())
        bal_sel = sel[~sel['_comp']]
        comp_sel = sel[sel['_comp']]
        sel_amt = float(bal_sel['기말잔액'].sum())
        key_sel = sel[sel['선정사유'].str.startswith('개별유의')]
        doc += [
            (head, '', ''),
            ('1. 모집단', '', ''),
            ('  정의', f'{base_txt} 현재 {acct} 거래처별 기말잔액', '조회서 발송 단위 = 거래처'),
            ('  출처', src, ''),
        ]
        if recon:
            doc.append(('  분개장 대사', f'명세 {recon[0]:,.0f}원 vs 분개장 계산 {recon[1]:,.0f}원 '
                                         f'(차이 {recon[0] - recon[1]:,.0f}원)',
                        f'거래처별 차이 {recon[2]}건 — 모집단_ 시트의 차이 열 확인'))
        elif stmt:
            doc.append(('  분개장 대사', '대사 불가', rf_note))
        doc += [
            ('  전체 거래처', f'{total_n:,}건 / {total_amt:,.0f}원', ''),
            ('  제외 — (-)잔액', _cnt(status.str.startswith('제외: (-)')), '조회 대상에서 빼고 별도 검토(선수금 성격 등)'),
            ('  제외 — 잔액 0', _cnt(status == '제외: 잔액 0'), ''),
            ('  제외 — 거래처 미지정', _cnt(status == '제외: 거래처 미지정'), '조회 불가 — 내역 별도 확인'),
        ]
        if min_amt:
            doc.append(('  제외 — 소액', _cnt(status.str.startswith('제외: 소액')),
                        f'소액제외기준 {min_amt:,.0f}원 미만 (감사인 판단)'))
        doc += [
            ('  표본추출 모집단', f'{len(elig):,}건 / {elig_amt:,.0f}원', '잔액 > 0, 거래처 지정'),
            ('2. 표본산정기준', '', ''),
            ('  개별유의금액', f'{key_amt:,.0f}원 이상 전수' if key_amt else '미지정',
             '전수 선정분은 표본크기와 별도'),
            ('  표본추출방법', method, _CONF_METHOD_DESC[method]),
            ('  표본크기 산정', basis, ''),
        ]
        if mus_info:
            doc += [('  신뢰수준', f"{mus_info['level']:.0%}", '통계표 수준'),
                    ('  허용왜곡표시(TM)', f"{mus_info['tm']:,.0f}원", ''),
                    ('  예상왜곡표시(EM)', f"{mus_info['em']:,.0f}원", '')]
        doc += [
            ('3. 표본선정수', '', ''),
            ('  개별유의 전수', f"{key_n:,}건 / {key_sel['기말잔액'].sum():,.0f}원", ''),
            (f'  {method} 추출', f"{meth_n:,}건 / {sel_amt - key_sel['기말잔액'].sum():,.0f}원",
             f'목표 {n}건' + (' — 구간초과 거래처는 1건으로 셈' if method == 'MUS' else '')),
            ('  잔액기준 소계', f'{len(bal_sel):,}건 / {sel_amt:,.0f}원',
             f'커버리지: 추출모집단 대비 {sel_amt / elig_amt:.1%}' if elig_amt else ''),
        ]
        if kind == '채무':
            tot_cr = float(pop['당기거래액'].sum()) if '당기거래액' in pop.columns else 0.0
            if tot_cr:
                sel_cr = float(sel['당기거래액'].sum())
                outside = int((comp_sel['분류'] != '표본추출 모집단').sum())
                doc += [
                    ('  완전성 추가선정', f'{len(comp_sel):,}건 / 잔액 {comp_sel["기말잔액"].sum():,.0f}원 · '
                                      f'당기거래액 {comp_sel["당기거래액"].sum():,.0f}원',
                     f'기준: {comp_basis} (기말잔액 0원 거래처 제외). 그중 소액·(-)잔액 등 잔액 모집단 밖 거래처 {outside}건'),
                    ('  당기거래액 모집단', f"{int((pop['당기거래액'] > 0).sum()):,}건 / {tot_cr:,.0f}원",
                     '해당 계정 대변 발생액(채무 증가) — 과소계상(완전성) 위험 대응'),
                    ('  당기거래액 커버리지', f'{sel_cr / tot_cr:.1%}',
                     '선정 거래처 전체(잔액기준+완전성)의 당기거래액 비중'),
                ]
            else:
                doc.append(('  완전성 추가선정', '해당 없음', '분개장에 이 계정의 거래처별 대변 발생액이 없음'))
        doc += [
            ('  합계', f'{len(sel):,}건 / 잔액 {float(sel["기말잔액"].sum()):,.0f}원', ''),
            ('4. 추출방법', '', ''),
            ('  정렬기준', '거래처명 오름차순', 'MUS·체계적 누적/간격 계산 순서'),
            ('  추출조건', ', '.join(f'{k} {v}' for k, v in extra.items()) or '-', ''),
            ('  난수 시드', _SAMPLING_SEED, ''),
            ('', '', ''),
        ]

        sname = _safe_sheet(f"모집단_{re.sub(r'[^가-힣a-zA-Z0-9]', '', acct)}")
        while sname in out:
            sname = _safe_sheet(f'{sname[:28]}_{len(out)}')
        cols = ['거래처명', '기말잔액'] + [c for c in ('분개장계산잔액', '차이', '당기거래액') if c in pop.columns] \
            + ['분류', '선정사유', '조회번호']
        out[sname] = pop.sort_values('기말잔액', ascending=False)[cols].reset_index(drop=True)
        fmt[sname] = {c: '#,##0' for c in ('기말잔액', '분개장계산잔액', '차이', '당기거래액')}
        print(f'    [채권채무조회서] {acct}({kind}, {method}) 모집단 {len(elig):,}건 → 표본 {len(sel)}건 '
              f'(전수 {key_n}·{method} {meth_n}' + (f'·완전성 {len(comp)}' if comp else '') + ')', flush=True)

    if mus_used:
        doc += [('[MUS 통계표 — 왜곡표시 0건 기준 신뢰계수, 예상왜곡표시는 EM×EF로 반영]', '', ''),
                ('신뢰수준', '신뢰계수(RF)', '확장계수(EF)')]
        doc += [(f'{lv:.0%}', rf_, ef) for lv, (rf_, ef) in sorted(_MUS_FACTORS.items())]
        doc.append(('산식', 'n = 모집단금액 × RF ÷ (TM − EM × EF)',
                    'AICPA 감사샘플링 가이드(Audit Sampling)'))

    result = {'표본설계': pd.DataFrame(doc, columns=['항목', '내용', '비고'])}
    if send:
        sd = pd.DataFrame(send)
        sd.insert(0, 'No', range(1, len(sd) + 1))
        for c in _CONF_TRACK_COLS:
            sd[c] = ''
        if sd['당기거래액'].isna().all():
            sd = sd.drop(columns=['당기거래액'])
        result['발송대상'] = sd
        fmt['발송대상'] = {'기말잔액': '#,##0', '당기거래액': '#,##0', '회신금액': '#,##0', '차이': '#,##0'}
        # 거래처별 1통: 선정된 거래처의 대상 계정 잔액을 모두 적어 한 장으로 발송
        accts = list(pops)
        merged = []
        for vendor, g in sd.groupby('거래처명', sort=False):
            row = {'거래처명': vendor, '구분': '/'.join(pd.unique(g['구분'])),
                   '조회번호': ', '.join(g['조회번호']), '선정계정': ', '.join(pd.unique(g['계정명']))}
            for a in accts:
                row[a] = pops[a].get(vendor, 0.0)
            merged.append(row)
        result['거래처별발송목록'] = pd.DataFrame(merged)
        fmt['거래처별발송목록'] = {a: '#,##0' for a in accts}
    result.update(out)
    result['_number_format_cols'] = fmt
    return result


# ── 29. 부가세 신고 vs 회계 차액분석 ──────────────────────────────────────────
# 2026-11-30 blue sky 요청(모듈화 검증앱 로드맵 4번을 분석메뉴로 편입).
# 자료: {회사}/data/vat 폴더
#   · 부가세신고요약.xlsx — 신고서 주요 칸(1~17번)을 신고기간별 금액·세액으로 옮겨 적는 양식.
#     없으면 첫 실행 때 분개장 기간에 맞춘 빈 양식을 만들어 준다.
#   · 홈택스 전자세금계산서(전자계산서) 목록 엑셀 — 머리행('승인번호'·'공급가액')으로 자동 인식,
#     매출/매입은 파일명(매출·매입) → 없으면 공급자/공급받는자 사업자번호 최빈값으로 판정.
# 대사(세 층):
#   ① 신고기간별: 과세표준 vs 매출계정 순매출, 매출세액 vs 부가세예수금 대변, 공제매입세액 vs
#      부가세대급금 차변, 세금계산서 발급·수취분 vs 전자세금계산서 목록 합계
#   ② 월별: 같은 항목을 월 단위로(기간귀속 차이 확인)
#   ③ 거래처별: 전자세금계산서 공급가액·세액 vs 분개장 매출계정·부가세계정 거래처별 금액
#      연결키: 사업자번호 우선 — 원장에 사업자번호 열이 있으면 그 값, 없으면 data/vat의 회사 거래처목록
#      (거래처코드/거래처명/사업자등록번호)으로 분개장 거래처코드→상호 순으로 번호를 붙이고, 그래도 없으면
#      계산서 목록의 같은 상호 번호를 빌려 씀. 끝까지 번호가 없는 건만 상호 정규화((주)·주식회사·공백 제거)로 연결
_VAT_DIR_NAME = 'vat'
_VAT_SUMMARY_FILE = '부가세신고요약.xlsx'
_VAT_SALES_ITEMS = [
    ('S1', '매출 과세 세금계산서 발급분 (1)'),
    ('S2', '매출 과세 매입자발행세금계산서 (2)'),
    ('S3', '매출 과세 신용카드·현금영수증 발행분 (3)'),
    ('S4', '매출 과세 기타(정규영수증 외 매출분) (4)'),
    ('S5', '매출 영세율 세금계산서 발급분 (5)'),
    ('S6', '매출 영세율 기타 (6)'),
    ('S7', '매출 예정신고 누락분 (7)'),
    ('S8', '매출 대손세액 가감 (8) — 세액만'),
    ('S9', '과세표준 및 매출세액 합계 (9)'),
]
_VAT_PURCH_ITEMS = [
    ('P10', '매입 세금계산서 수취분 일반매입 (10)'),
    ('P10_1', '매입 수출기업 수입분 납부유예 (10-1)'),
    ('P11', '매입 세금계산서 수취분 고정자산 매입 (11)'),
    ('P12', '매입 예정신고 누락분 (12)'),
    ('P13', '매입 매입자발행세금계산서 (13)'),
    ('P14', '매입 그 밖의 공제매입세액 (14) — 신용카드매출전표 수취분 등'),
    ('P15', '매입세액 합계 (15)'),
    ('P16', '공제받지 못할 매입세액 (16)'),
    ('P17', '차감계(공제매입세액) (17)'),
]
_VAT_OTHER_ITEMS = [('E1', '면세사업 수입금액(계산서 발급 등) — 참고')]
_VAT_KINDS = ('매출', '매출세액', '매입세액')
_VAT_DEFAULT_TOL = 1000


def _vat_period(ts) -> str:
    """일자 → 'YYYY년 N기 예정/확정' (법인 신고기간: 1~3 / 4~6 / 7~9 / 10~12월)."""
    m = ts.month
    return f'{ts.year}년 {1 if m <= 6 else 2}기 {"예정" if m in (1, 2, 3, 7, 8, 9) else "확정"}'


def _vat_norm_name(s) -> str:
    s = unicodedata.normalize('NFKC', str(s or ''))
    s = re.sub(r'\(\s*(주|유|합|재|사|의)\s*\)|㈜|㈔|주식회사|유한회사|유한책임회사|합자회사|합명회사|'
               r'사단법인|재단법인|\(株\)', '', s)
    s = re.sub(r'[\s\.\,\-_·&\(\)\[\]\'"/]', '', s)
    return s.upper()


def _vat_dir():
    return os.path.join(_COMPANY_DIR or '', 'data', _VAT_DIR_NAME)


def _vat_write_summary_template(path: str, periods: list) -> None:
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    os.makedirs(os.path.dirname(path), exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '신고서요약'
    head = ['코드', '신고서 항목(칸 번호)'] + [f'{p} {k}' for p in periods for k in ('금액', '세액')]
    ws.append(head)
    hf, side = PatternFill('solid', fgColor='2F5496'), Side(style='thin', color='BFBFBF')
    bd = Border(left=side, right=side, top=side, bottom=side)
    for c in ws[1]:
        c.fill, c.font, c.border = hf, Font(bold=True, color='FFFFFF'), bd
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    sub = PatternFill('solid', fgColor='DDEBF7')
    inp = PatternFill('solid', fgColor='FFF2CC')
    for code, lab in _VAT_SALES_ITEMS + _VAT_PURCH_ITEMS + _VAT_OTHER_ITEMS:
        ws.append([code, lab] + [None] * (2 * len(periods)))
        r = ws.max_row
        total = code in ('S9', 'P15', 'P17')
        for ci in range(1, len(head) + 1):
            cell = ws.cell(row=r, column=ci)
            cell.border = bd
            if ci > 2:
                cell.number_format = '#,##0'
                cell.fill = sub if total else inp
        if total:
            ws.cell(row=r, column=2).font = Font(bold=True)
    ws.column_dimensions['A'].width = 7
    ws.column_dimensions['B'].width = 52
    for ci in range(3, len(head) + 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(ci)].width = 16
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = 'C2'
    notes = [
        '작성방법',
        '1. 부가가치세 신고서(일반과세자) 각 칸의 금액·세액을 신고기간 열에 옮겨 적습니다(원 단위).',
        '2. 합계 칸(9·15·17, 파란색)은 비워 두면 앱이 계산합니다. 적으면 적은 값을 씁니다.',
        '3. 예정신고를 하지 않고(예정고지) 확정신고에 6개월분을 신고했다면 예정 열을 비워 두세요 — '
        '확정 열을 6개월 분개장과 비교합니다.',
        '4. 수정신고·경정청구가 있으면 최종 신고 금액을 적고 비고에 남겨 주세요.',
        '5. 홈택스 전자세금계산서 목록(매출·매입) 엑셀을 이 폴더에 함께 넣으면 거래처별 대사까지 합니다. '
        '파일명에 "매출"/"매입"을 넣어 두면 구분이 정확합니다.',
        '6. 주사업장 총괄납부·사업자단위과세가 아니면 사업장별 신고서 금액을 합산해 적습니다.',
    ]
    r0 = ws.max_row + 2
    for i, t in enumerate(notes):
        ws.cell(row=r0 + i, column=2, value=t).font = Font(bold=(i == 0), color='1F4E78' if i == 0 else '404040')
    wb.save(path)


def _vat_read_summary(path: str) -> dict:
    """신고서요약 → {기간: {코드: [금액, 세액]}}. 값이 하나도 없는 기간은 뺀다."""
    raw = pd.read_excel(path, header=None, dtype=object)
    head = [str(v).strip() if pd.notna(v) else '' for v in raw.iloc[0]]
    cols = {}
    for ci, h in enumerate(head):
        m = re.match(r'^(.*?)\s*(금액|세액)$', h)
        if m and m.group(1):
            cols.setdefault(m.group(1).strip(), {})[m.group(2)] = ci
    out = {}
    for _, row in raw.iloc[1:].iterrows():
        code = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ''
        if not re.match(r'^[SPE]\d', code):
            continue
        for per, cc in cols.items():
            vals = []
            for k in ('금액', '세액'):
                v = row.iloc[cc[k]] if k in cc else None
                v = _to_numeric_amount(pd.Series([v])).iloc[0] if pd.notna(v) and str(v).strip() != '' else None
                vals.append(None if v is None else float(v))
            out.setdefault(per, {})[code] = vals
    out = {p: d for p, d in out.items() if any(v is not None for vs in d.values() for v in vs)}
    for d in out.values():   # 합계 칸 비어 있으면 계산
        def _s(codes, j):
            xs = [d.get(c, [None, None])[j] for c in codes]
            return sum(x for x in xs if x is not None) if any(x is not None for x in xs) else None
        s9 = d.setdefault('S9', [None, None])
        if s9[0] is None:
            s9[0] = _s(['S1', 'S2', 'S3', 'S4', 'S5', 'S6', 'S7'], 0)
        if s9[1] is None:
            s9[1] = _s(['S1', 'S2', 'S3', 'S4', 'S5', 'S6', 'S7', 'S8'], 1)
        p15 = d.setdefault('P15', [None, None])
        for j in (0, 1):
            if p15[j] is None:
                v = _s(['P10', 'P11', 'P12', 'P13', 'P14'], j)
                ded = d.get('P10_1', [None, None])[j]
                p15[j] = None if v is None else v - (ded or 0)
        p17 = d.setdefault('P17', [None, None])
        for j in (0, 1):
            if p17[j] is None and p15[j] is not None:
                p17[j] = p15[j] - (d.get('P16', [None, None])[j] or 0)
    return out


def _vat_read_invoice_file(path: str):
    """홈택스 전자(세금)계산서 목록 → DataFrame[작성일자, 승인번호, 사업자번호, 상호, 공급가액, 세액, 종류, 방향]."""
    try:
        if path.lower().endswith('.csv'):
            raw = None
            for enc in ('utf-8-sig', 'cp949'):
                try:
                    raw = pd.read_csv(path, header=None, dtype=object, encoding=enc)
                    break
                except UnicodeDecodeError:
                    continue
        else:
            raw = pd.read_excel(path, header=None, dtype=object)
    except Exception as e:
        print(f'    [부가세] {os.path.basename(path)} 읽기 실패: {e}', flush=True)
        return None
    if raw is None:
        return None
    hr = None
    for i in range(min(30, len(raw))):
        cells = [re.sub(r'\s', '', str(v)) for v in raw.iloc[i] if pd.notna(v)]
        if '공급가액' in cells and any(c in cells for c in ('승인번호', '작성일자', '발급일자')):
            hr = i
            break
    if hr is None:
        return None
    head = [re.sub(r'\s', '', str(v)) if pd.notna(v) else '' for v in raw.iloc[hr]]
    body = raw.iloc[hr + 1:].reset_index(drop=True)

    def _idx(names, start=0):
        for i in range(start, len(head)):
            if head[i] in names:
                return i
        return None
    i_date = _idx(('작성일자', '발급일자', '일자'))
    i_appr = _idx(('승인번호',))
    i_amt, i_tax = _idx(('공급가액',)), _idx(('세액',))
    i_sreg = next((i for i, h in enumerate(head) if '공급자' in h and '등록번호' in h), None)
    i_breg = next((i for i, h in enumerate(head) if '공급받는자' in h and '등록번호' in h), None)
    i_sname = _idx(('상호', '공급자상호'), i_sreg or 0) if i_sreg is not None else None
    i_bname = _idx(('상호', '공급받는자상호'), i_breg) if i_breg is not None else None
    i_kind = next((i for i, h in enumerate(head) if '종류' in h or '분류' in h), None)
    if i_date is None or i_amt is None:
        return None

    fname = os.path.basename(path)
    direction = '매출' if '매출' in fname else '매입' if '매입' in fname else None
    regs = lambda i: body.iloc[:, i].astype(str).str.replace(r'\D', '', regex=True) if i is not None else None
    sreg, breg = regs(i_sreg), regs(i_breg)
    if direction is None and sreg is not None and breg is not None and len(body):
        s_top = sreg.value_counts(normalize=True)
        b_top = breg.value_counts(normalize=True)
        direction = '매출' if (s_top.iloc[0] if len(s_top) else 0) >= (b_top.iloc[0] if len(b_top) else 0) else '매입'
    if direction is None:
        print(f'    [부가세] {fname}: 매출/매입 구분 불가 — 파일명에 "매출" 또는 "매입"을 넣어 주세요', flush=True)
        return None
    i_name, reg = (i_bname, breg) if direction == '매출' else (i_sname, sreg)
    if i_name is None:
        i_name = _idx(('거래처명', '거래처', '상호'))
    df = pd.DataFrame({
        '작성일자': pd.to_datetime(body.iloc[:, i_date].astype(str).str.strip(), errors='coerce'),
        '승인번호': body.iloc[:, i_appr].astype(str).str.strip() if i_appr is not None else '',
        '사업자번호': reg if reg is not None else '',
        '상호': body.iloc[:, i_name].astype(str).str.strip() if i_name is not None else '',
        '공급가액': _to_numeric_amount(body.iloc[:, i_amt]),
        '세액': _to_numeric_amount(body.iloc[:, i_tax]) if i_tax is not None else 0.0,
    })
    kind_txt = body.iloc[:, i_kind].astype(str) if i_kind is not None else pd.Series('', index=body.index)
    is_plain = ('계산서' in fname and '세금계산서' not in fname)
    df['종류'] = np.where(kind_txt.str.contains('세금') | (~kind_txt.str.contains('계산서') & (not is_plain)),
                        '세금계산서', '계산서')
    df['방향'] = direction
    df['파일'] = fname
    df = df[df['작성일자'].notna()]
    if i_appr is not None:
        df = df[df['승인번호'].str.len() > 5].drop_duplicates('승인번호')
    return df


_VAT_CODE_COLS = ('거래처코드', '거래처 코드', '거래처CD')
_VAT_MASTER_NAME_COLS = ('거래처명', '상호', '상호(법인명)', '거래처', '회사명')
_VAT_MASTER_CODE_COLS = ('거래처코드', '코드', '거래처CD', '거래처번호')


def _vat_clean_reg(v) -> str:
    """사업자등록번호 → 숫자 10자리. 10자리가 아니면(주민번호·빈칸·마스킹) ''."""
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return ''
    if isinstance(v, (int, float)):
        v = f'{int(v):010d}'
    s = re.sub(r'\.0+$', '', str(v).strip())     # 숫자로 저장된 번호의 '.0' 꼬리
    d = re.sub(r'\D', '', s)
    if len(d) == 9:                               # 앞자리 0이 숫자 변환으로 빠진 경우
        d = '0' + d
    return d if len(d) == 10 and d != '0000000000' else ''


def _vat_clean_code(v) -> str:
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return ''
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).strip()
    return '' if s.lower() in ('nan', 'none') else s


def _vat_find_reg_col(df: pd.DataFrame):
    """분개장(원장)의 거래처 사업자번호 열. 값의 30% 이상이 10자리 번호일 때만 인정."""
    for c in df.columns:
        n = re.sub(r'\s', '', str(c))
        if '사업자' in n and ('번호' in n or '등록' in n):
            vals = df[c].dropna()
            if len(vals) and vals.head(5000).apply(_vat_clean_reg).astype(bool).mean() >= 0.3:
                return c
    return None


def _vat_read_vendor_master(path: str):
    """회사 거래처등록 목록(거래처코드 / 거래처명 / 사업자등록번호) → DataFrame 또는 None(형식 아님)."""
    try:
        raw = pd.read_csv(path, header=None, dtype=object, encoding='utf-8-sig') if path.lower().endswith('.csv') \
            else pd.read_excel(path, header=None, dtype=object)
    except Exception:
        try:
            raw = pd.read_csv(path, header=None, dtype=object, encoding='cp949')
        except Exception:
            return None
    for i in range(min(30, len(raw))):
        head = [re.sub(r'\s', '', str(v)) if pd.notna(v) else '' for v in raw.iloc[i]]
        if '공급가액' in head:
            return None
        i_reg = next((j for j, h in enumerate(head) if '사업자' in h and ('번호' in h or '등록' in h)), None)
        i_name = next((j for j, h in enumerate(head) if h in _VAT_MASTER_NAME_COLS), None)
        if i_reg is None or i_name is None:
            continue
        i_code = next((j for j, h in enumerate(head) if h in _VAT_MASTER_CODE_COLS), None)
        body = raw.iloc[i + 1:]
        m = pd.DataFrame({'거래처코드': body.iloc[:, i_code].apply(_vat_clean_code) if i_code is not None else '',
                          '거래처명': body.iloc[:, i_name].fillna('').astype(str).str.strip(),
                          '사업자번호': body.iloc[:, i_reg].apply(_vat_clean_reg)})
        m = m[m['사업자번호'] != '']
        return m if len(m) else None
    return None


def _vat_unique_map(keys: pd.Series, regs: pd.Series) -> dict:
    """키 → 사업자번호. 같은 키에 번호가 둘 이상이면(동명이인 거래처) 연결에 쓰지 않는다."""
    t = pd.DataFrame({'k': keys, 'r': regs})
    t = t[(t['k'] != '') & (t['r'] != '')].drop_duplicates()
    n = t.groupby('k')['r'].nunique()
    t = t[t['k'].isin(n[n == 1].index)]
    return dict(zip(t['k'], t['r']))


def _vat_assign_keys(J: dict, inv: pd.DataFrame, master) -> dict:
    """분개장 행·계산서 행에 연결키(_k)와 연결기준을 붙인다.
    분개장: 원장 사업자번호 → 거래처목록(코드) → 거래처목록(상호) → 계산서 목록의 같은 상호 번호 → 상호.
    계산서: 사업자번호(10자리) → 상호. 키는 'R'+번호 또는 'N'+정규화 상호."""
    code2reg = name2reg_m = {}
    if master is not None:
        code2reg = _vat_unique_map(master['거래처코드'], master['사업자번호'])
        name2reg_m = _vat_unique_map(master['거래처명'].apply(_vat_norm_name), master['사업자번호'])
    if not inv.empty:
        inv['_reg'] = inv['사업자번호'].apply(_vat_clean_reg)
        inv['_n'] = inv['상호'].apply(_vat_norm_name)
        inv['_k'] = np.where(inv['_reg'] != '', 'R' + inv['_reg'], 'N' + inv['_n'])
    stats = {}
    for kind, p in J.items():
        if p is None or p.empty:
            continue
        direction = '매출' if kind in ('매출', '매출세액') else '매입'
        t = inv[inv['방향'] == direction] if not inv.empty else inv
        name2reg_i = _vat_unique_map(t['_n'], t['_reg']) if not t.empty else {}
        norm = p['거래처'].apply(_vat_norm_name)
        reg, basis = [], []
        for rj, code, nm in zip(p['_reg_j'], p['거래처코드'], norm):
            if rj:
                reg.append(rj); basis.append('원장 번호')
            elif code and code in code2reg:
                reg.append(code2reg[code]); basis.append('거래처목록 코드')
            elif nm and nm in name2reg_m:
                reg.append(name2reg_m[nm]); basis.append('거래처목록 상호')
            elif nm and nm in name2reg_i:
                reg.append(name2reg_i[nm]); basis.append('계산서 목록 상호')
            else:
                reg.append(''); basis.append('상호' if nm else '거래처 없음')
        p['_reg'] = reg
        p['연결기준'] = basis
        p['_k'] = np.where(p['_reg'] != '', 'R' + p['_reg'], np.where(norm != '', 'N' + norm, ''))
        J[kind] = p
        stats[kind] = pd.Series(basis).value_counts().to_dict()
    return stats


def _vat_journal_parts(df: pd.DataFrame, accts: dict) -> dict:
    """구분별 분개장 금액행 → {구분: DataFrame[일자, 거래처, 금액]} (매출=대변−차변, 매출세액=대변, 매입세액=차변)."""
    out = {}
    dt = pd.to_datetime(df[COL_DATE], errors='coerce')
    dr = pd.to_numeric(df[COL_DEBIT], errors='coerce').fillna(0)
    cr = pd.to_numeric(df[COL_CREDIT], errors='coerce').fillna(0)
    vend = df[COL_CLIENT].fillna('').astype(str).str.strip() if COL_CLIENT in df.columns \
        else pd.Series('', index=df.index)
    code_col = next((c for c in _VAT_CODE_COLS if c in df.columns), None)
    codes = df[code_col].apply(_vat_clean_code) if code_col else pd.Series('', index=df.index)
    reg_col = _vat_find_reg_col(df)
    regs = df[reg_col].apply(_vat_clean_reg) if reg_col else pd.Series('', index=df.index)
    for kind, names in accts.items():
        mask = pd.Series(False, index=df.index)
        for a in names:
            m = _account_match_flexible(df[COL_ACCOUNT], a, allow_reverse=False)
            if not m.any():
                print(f'    [부가세] ⚠ {kind} 계정 "{a}" — 분개장에 없음(계정명 확인)', flush=True)
            mask |= m
        amt = cr - dr if kind == '매출' else cr if kind == '매출세액' else dr
        part = pd.DataFrame({'일자': dt[mask], '거래처': vend[mask], '금액': amt[mask],
                             '계정': df.loc[mask, COL_ACCOUNT].astype(str),
                             '거래처코드': codes[mask], '_reg_j': regs[mask]})
        out[kind] = part[part['일자'].notna()]
    return out


def _vat_default_accounts(df: pd.DataFrame) -> dict:
    names = pd.Series(df[COL_ACCOUNT].dropna().astype(str).unique())
    n = names.str.replace(r'\s', '', regex=True)
    sales = names[n.str.endswith('매출') | n.str.contains('매출액') | n.str.contains('매출할인|매출환입|매출에누리')]
    sales = sales[~n[sales.index].str.contains('원가|채권|외상|선수|미수')]
    out_vat = names[n.str.contains('예수금') & n.str.contains('부가')]
    in_vat = names[n.str.contains('대급금') & n.str.contains('부가')]
    return {'매출': sales.tolist(), '매출세액': out_vat.tolist(), '매입세액': in_vat.tolist()}


def analyze_vat_reconciliation(df: pd.DataFrame, params_list: list) -> dict:
    """29. 부가세 신고 vs 회계 차액분석."""
    rows = [p for p in params_list if _nv(p.get('계정과목', ''))]
    accts = {k: [] for k in _VAT_KINDS}
    tol = None
    for p in rows:
        kind = _nv(str(p.get('구분', ''))).replace(' ', '')
        kind = {'매출세액': '매출세액', '부가세예수금': '매출세액', '예수금': '매출세액', '매입세액': '매입세액',
                '부가세대급금': '매입세액', '대급금': '매입세액', '매출': '매출', '수익': '매출'}.get(kind)
        if kind:
            accts[kind].append(_nv(p.get('계정과목', '')))
        t = _sampling_param_amount(p.get('허용차이'))
        if t is not None and tol is None:
            tol = t
    tol = _VAT_DEFAULT_TOL if tol is None else tol
    guessed = [k for k, v in accts.items() if not v]
    if guessed:
        dflt = _vat_default_accounts(df)
        for k in guessed:
            accts[k] = dflt[k]
    for k in _VAT_KINDS:
        print(f'    [부가세] {k} 계정: {accts[k] or "없음"}' + (' (자동 추정)' if k in guessed else ''), flush=True)

    dates = pd.to_datetime(df[COL_DATE], errors='coerce').dropna()
    if dates.empty:
        return {'자료현황': pd.DataFrame({'안내': ['분개장에 전표일자가 없습니다.']})}
    months = pd.period_range(dates.min().to_period('M'), dates.max().to_period('M'), freq='M')
    periods = list(dict.fromkeys(_vat_period(m.to_timestamp()) for m in months))

    vdir = _vat_dir()
    spath = os.path.join(vdir, _VAT_SUMMARY_FILE)
    created = False
    if not os.path.exists(spath):
        _vat_write_summary_template(spath, periods)
        created = True
        print(f'    [부가세] 신고서 요약 양식 생성: data/{_VAT_DIR_NAME}/{_VAT_SUMMARY_FILE} — 신고서 금액을 채운 뒤 다시 실행', flush=True)
    summary = {} if created else _vat_read_summary(spath)

    inv_files = sorted(f for f in os.listdir(vdir) if f.lower().endswith(('.xlsx', '.xls', '.csv'))
                       and not f.startswith('~$') and f != _VAT_SUMMARY_FILE) if os.path.isdir(vdir) else []
    inv_parts, file_rows, masters = [], [], []
    for f in inv_files:
        mt = _vat_read_vendor_master(os.path.join(vdir, f))
        if mt is not None:
            masters.append(mt)
            file_rows.append((f, '거래처목록', f'{len(mt):,}건', '', '',
                              '사업자번호 있는 거래처 — 분개장 거래처코드·상호에 번호를 붙이는 데 사용'))
            continue
        t = _vat_read_invoice_file(os.path.join(vdir, f))
        if t is None or t.empty:
            file_rows.append((f, '인식 못함', '', '', '', '머리행에 공급가액·승인번호(또는 작성일자)가 있는 목록인지 확인'))
            continue
        lo, hi = dates.min().normalize(), dates.max().normalize()
        out_rng = int(((t['작성일자'] < lo) | (t['작성일자'] > hi)).sum())
        t = t[(t['작성일자'] >= lo) & (t['작성일자'] <= hi)]
        inv_parts.append(t)
        file_rows.append((f, t['방향'].iloc[0] if len(t) else '', f'{len(t):,}건', f"{t['공급가액'].sum():,.0f}",
                          f"{t['세액'].sum():,.0f}", f'분개장 기간 밖 {out_rng}건 제외' if out_rng else ''))
    inv = pd.concat(inv_parts, ignore_index=True) if inv_parts else \
        pd.DataFrame(columns=['작성일자', '승인번호', '사업자번호', '상호', '공급가액', '세액', '종류', '방향', '파일'])
    master = pd.concat(masters, ignore_index=True) if masters else None
    J = _vat_journal_parts(df, accts)
    link_stats = _vat_assign_keys(J, inv, master)
    reg_col = _vat_find_reg_col(df)

    # ── ① 신고기간별 ──
    def _jsum(kind, pers):
        p = J.get(kind)
        if p is None or p.empty:
            return None
        return float(p.loc[p['일자'].apply(_vat_period).isin(pers), '금액'].sum())

    def _isum(direction, col, pers, kind=None):
        t = inv[inv['방향'] == direction]
        if kind:
            t = t[t['종류'] == kind]
        if t.empty:
            return None
        return float(t.loc[t['작성일자'].apply(_vat_period).isin(pers), col].sum())

    def _g(d, code, j):
        return d.get(code, [None, None])[j] if d else None

    def _add(xs):
        xs = [x for x in xs if x is not None]
        return sum(xs) if xs else None

    groups = []   # (표시 기간, 신고서 dict, 분개장 기간목록)
    for p in periods:
        if p.endswith('예정'):
            conf = p.replace('예정', '확정')
            if p not in summary and conf in summary:
                continue   # 예정 미신고 → 확정에 합산
            groups.append((p, summary.get(p), [p]))
        else:
            pre = p.replace('확정', '예정')
            merged = pre in periods and pre not in summary and p in summary
            groups.append((p + (' (예정 미신고 — 6개월분)' if merged else ''), summary.get(p),
                           [pre, p] if merged else [p]))

    NOTE = {
        '과세표준': '차이 원인 점검: 고정자산 매각(과세표준 포함·매출 아님), 간주공급, 선발행 세금계산서, 면세매출(과세표준 제외), '
                 '영업외수익 중 과세분(임대료·부산물), 매출할인·에누리 처리, 기간귀속',
        '발급분': '전자세금계산서 목록(작성일자 기준) — 종이·수정분, 지연발급, 사업장별 목록 누락 확인',
        '매출세액': '부가세예수금 대변 발생액 — 기간말 정리분개(예수금 차변)는 제외됨. 대손세액·수정신고·카드발행세액공제 확인',
        '매입세액': '부가세대급금 차변 발생액 — 불공제분을 대급금에 올렸다가 대체했는지, 의제매입·카드매입 포함 여부 확인',
        '수취분': '전자세금계산서 매입 목록 — 지연수취·종이세금계산서·사업장별 목록 누락, 고정자산 매입 포함 여부 확인',
    }
    period_rows = []

    def _cmp(per, item, rep, label, other, note):
        if rep is None and other is None:
            return
        diff = None if rep is None or other is None else rep - other
        verdict = '자료없음' if diff is None else ('일치' if abs(diff) <= tol else '차이')
        period_rows.append({'신고기간': per, '대사항목': item, '신고서': rep, '비교대상': label,
                            '비교금액': other, '차이(신고서−비교)': diff, '판정': verdict, '점검사항': note})

    tot = {}
    for disp, d, pers in groups:
        vals = [
            ('과세표준(9) vs 매출계정 순매출', _g(d, 'S9', 0), '분개장 매출계정(대변−차변)', _jsum('매출', pers), NOTE['과세표준']),
            ('세금계산서 발급분 금액(1+5) vs 전자세금계산서 매출', _add([_g(d, 'S1', 0), _g(d, 'S5', 0)]) if d else None,
             '홈택스 매출 목록 공급가액', _isum('매출', '공급가액', pers, '세금계산서'), NOTE['발급분']),
            ('세금계산서 발급분 세액(1) vs 전자세금계산서 매출세액', _g(d, 'S1', 1), '홈택스 매출 목록 세액',
             _isum('매출', '세액', pers, '세금계산서'), NOTE['발급분']),
            ('매출세액 합계(9) vs 부가세예수금', _g(d, 'S9', 1), '분개장 부가세예수금 대변', _jsum('매출세액', pers),
             NOTE['매출세액']),
            ('공제매입세액(17) vs 부가세대급금', _g(d, 'P17', 1), '분개장 부가세대급금 차변', _jsum('매입세액', pers),
             NOTE['매입세액']),
            ('세금계산서 수취분 금액(10+11) vs 전자세금계산서 매입', _add([_g(d, 'P10', 0), _g(d, 'P11', 0)]) if d else None,
             '홈택스 매입 목록 공급가액', _isum('매입', '공급가액', pers, '세금계산서'), NOTE['수취분']),
            ('세금계산서 수취분 세액(10+11) vs 전자세금계산서 매입세액', _add([_g(d, 'P10', 1), _g(d, 'P11', 1)]) if d else None,
             '홈택스 매입 목록 세액', _isum('매입', '세액', pers, '세금계산서'), NOTE['수취분']),
            ('면세 수입금액 vs 전자계산서 매출', _g(d, 'E1', 0), '홈택스 전자계산서(면세) 매출 공급가액',
             _isum('매출', '공급가액', pers, '계산서'), '면세사업 수입금액 — 과세표준에 포함되지 않음'),
        ]
        for item, rep, label, other, note in vals:
            _cmp(disp, item, rep, label, other, note)
            t = tot.setdefault(item, [None, label, None, note])
            t[0] = _add([t[0], rep])
            t[2] = _add([t[2], other])
        if d:
            pay = None if _g(d, 'S9', 1) is None or _g(d, 'P17', 1) is None else _g(d, 'S9', 1) - _g(d, 'P17', 1)
            period_rows.append({'신고기간': disp, '대사항목': '납부(환급)세액 = 매출세액(9) − 공제매입세액(17)',
                                '신고서': pay, '비교대상': '', '비교금액': None, '차이(신고서−비교)': None,
                                '판정': '참고', '점검사항': '미지급세금·미수금(환급) 계상액과 대사'})
    for item, (rep, label, other, note) in tot.items():
        _cmp('연간 합계', item, rep, label, other, note)
    if not summary:
        period_rows.insert(0, {'신고기간': '-', '대사항목': '부가세신고요약 미작성', '신고서': None, '비교대상': '',
                               '비교금액': None, '차이(신고서−비교)': None, '판정': '자료없음',
                               '점검사항': f'data/{_VAT_DIR_NAME}/{_VAT_SUMMARY_FILE} 에 신고서 금액을 입력하면 신고서 대사를 합니다. '
                                       '아래는 분개장·전자세금계산서 목록끼리 비교한 금액입니다.'})
    period_df = pd.DataFrame(period_rows)

    # ── ② 월별 ──
    def _monthly(series_df, dcol, vcol):
        if series_df is None or series_df.empty:
            return pd.Series(dtype=float)
        return series_df.groupby(series_df[dcol].dt.to_period('M'))[vcol].sum()
    sales_inv = inv[inv['방향'] == '매출']
    buy_inv = inv[inv['방향'] == '매입']
    m_cols = {
        '분개장 순매출': _monthly(J.get('매출'), '일자', '금액'),
        '전자(세금)계산서 매출 공급가액': _monthly(sales_inv, '작성일자', '공급가액'),
        '부가세예수금 대변': _monthly(J.get('매출세액'), '일자', '금액'),
        '전자세금계산서 매출세액': _monthly(sales_inv, '작성일자', '세액'),
        '부가세대급금 차변': _monthly(J.get('매입세액'), '일자', '금액'),
        '전자세금계산서 매입세액': _monthly(buy_inv, '작성일자', '세액'),
    }
    mdf = pd.DataFrame({'월': [str(m) for m in months]})
    for c, s in m_cols.items():
        mdf[c] = [float(s.get(m, 0.0)) for m in months]
    mdf.insert(1, '신고기간', [_vat_period(m.to_timestamp()) for m in months])
    if not sales_inv.empty:
        mdf['매출 차이(분개장−계산서)'] = mdf['분개장 순매출'] - mdf['전자(세금)계산서 매출 공급가액']
        mdf['매출세액 차이(예수금−계산서)'] = mdf['부가세예수금 대변'] - mdf['전자세금계산서 매출세액']
    if not buy_inv.empty:
        mdf['매입세액 차이(대급금−계산서)'] = mdf['부가세대급금 차변'] - mdf['전자세금계산서 매입세액']
    total = {c: mdf[c].sum() for c in mdf.columns if c not in ('월', '신고기간')}
    mdf = pd.concat([mdf, pd.DataFrame([{'월': '합계', '신고기간': '', **total}])], ignore_index=True)

    # ── ③ 거래처별 ──
    def _vendor_table(direction):
        t = inv[inv['방향'] == direction].copy()
        if t.empty:
            return None, None
        g = t.groupby('_k').agg(상호=('상호', 'first'), 사업자번호=('_reg', 'first'),
                                건수=('공급가액', 'size'), 공급가액=('공급가액', 'sum'), 세액=('세액', 'sum'))
        jnames, jbasis = {}, {}
        jt_kind = '매출세액' if direction == '매출' else '매입세액'
        cols = {}
        for kind, lab in ((('매출', '분개장 매출계정') if direction == '매출' else (None, None)),
                          (jt_kind, '분개장 ' + ('부가세예수금' if direction == '매출' else '부가세대급금'))):
            if kind is None:
                continue
            p = J.get(kind)
            if p is None or p.empty:
                continue
            p = p[p['_k'] != '']
            cols[lab] = p.groupby('_k')['금액'].sum()
            for k, sub in p.groupby('_k'):
                jnames.setdefault(k, set()).update(sub['거래처'].unique())
                jbasis.setdefault(k, set()).update(sub['연결기준'].unique())
            first = p.groupby('_k').agg(거래처=('거래처', 'first'), reg=('_reg', 'first'))
            extra = [k for k in cols[lab].index if k not in g.index]
            if extra:
                g = pd.concat([g, pd.DataFrame({'상호': first.loc[extra, '거래처'].values,
                                                '사업자번호': first.loc[extra, 'reg'].values, '건수': 0,
                                                '공급가액': 0.0, '세액': 0.0}, index=extra)])
        g = g[g.index != '']
        g.insert(2, '분개장 거래처명', [', '.join(sorted(jnames.get(k, set()))[:5]) for k in g.index])
        g.insert(3, '연결기준', [('상호' if not k.startswith('R') else '사업자번호 ← ' + ', '.join(
            sorted(jbasis[k])) if k in jbasis else '사업자번호(분개장 없음)') for k in g.index])
        for lab, s in cols.items():
            g[lab] = s.reindex(g.index).fillna(0.0)
        tax_lab = '분개장 ' + ('부가세예수금' if direction == '매출' else '부가세대급금')
        if direction == '매출' and '분개장 매출계정' in g:
            g['공급가액 차이(계산서−분개장)'] = g['공급가액'] - g['분개장 매출계정']
        if tax_lab in g:
            g['세액 차이(계산서−분개장)'] = g['세액'] - g[tax_lab]

        def _judge(r):
            has_inv = r['건수'] > 0
            jvals = [r[c] for c in (('분개장 매출계정', tax_lab) if direction == '매출' else (tax_lab,)) if c in r]
            has_j = any(abs(v) > tol for v in jvals)
            if has_inv and not has_j:
                return '계산서만(분개장 거래처 없음)'
            if has_j and not has_inv:
                return '분개장만(계산서 없음)'
            diffs = [abs(r[c]) for c in ('공급가액 차이(계산서−분개장)', '세액 차이(계산서−분개장)') if c in r]
            return '일치' if all(x <= tol for x in diffs) else '차이'
        g['판정'] = g.apply(_judge, axis=1)
        g['건수'] = g['건수'].astype(int)
        diff_cols = [c for c in g.columns if '차이' in c]
        g['_abs'] = g[diff_cols].abs().max(axis=1) if diff_cols else 0
        g = g.sort_values(['_abs', '공급가액'], ascending=False).drop(columns='_abs').reset_index(drop=True)
        stat = g['판정'].value_counts().to_dict()
        return g, stat

    sales_v, sales_stat = _vendor_table('매출')
    buy_v, buy_stat = _vendor_table('매입')

    # ── 자료현황 ──
    doc = [('[자료]', '', '', '', '', ''),
           ('부가세신고요약', '새로 생성 — 입력 필요' if created else ('입력됨' if summary else '비어 있음'),
            ', '.join(summary) if summary else '', '', '', f'data/{_VAT_DIR_NAME}/{_VAT_SUMMARY_FILE}')]
    doc += [('전자(세금)계산서 목록: ' + r[0], *r[1:]) for r in file_rows] or \
        [('전자(세금)계산서 목록', '없음', '', '', '', f'홈택스 목록 엑셀을 data/{_VAT_DIR_NAME}에 넣으면 거래처별 대사')]
    doc += [('', '', '', '', '', ''), ('[분개장 계정]', '계정', '', '금액 합계', '', '')]
    for k in _VAT_KINDS:
        p = J.get(k)
        doc.append((k, ', '.join(accts[k]) or '없음', '자동 추정' if k in guessed else 'task_list 지정',
                    f"{p['금액'].sum():,.0f}" if p is not None and not p.empty else '-', '',
                    {'매출': '대변−차변', '매출세액': '대변 발생액', '매입세액': '차변 발생액'}[k]))
    doc += [('', '', '', '', '', ''), ('[결과 요약]', '', '', '', '', '')]
    vc = period_df['판정'].value_counts().to_dict() if not period_df.empty else {}
    doc.append(('신고기간 대사', ' / '.join(f'{k} {v}' for k, v in vc.items()) or '-', '', '', '',
                f'허용차이 {tol:,.0f}원'))
    for lab, st in (('매출 거래처 대사', sales_stat), ('매입 거래처 대사', buy_stat)):
        if st:
            doc.append((lab, ' / '.join(f'{k} {v}' for k, v in st.items()), '', '', '', '사업자번호 우선, 없으면 상호'))
    doc += [('', '', '', '', '', ''), ('[거래처 연결기준 — 분개장 행 수]', '', '', '', '', ''),
            ('원장 사업자번호 열', reg_col or '없음', '', '', '', '분개장에 사업자번호 열이 있으면 그 번호로 바로 연결'),
            ('거래처목록', f'{len(master):,}건' if master is not None else '없음', '', '', '',
             f'data/{_VAT_DIR_NAME}에 거래처코드·거래처명·사업자등록번호 목록을 넣으면 코드→상호 순으로 번호를 붙임')]
    for kind, st in link_stats.items():
        doc.append((kind, ' / '.join(f'{k} {v:,}' for k, v in st.items()), '', '', '', ''))
    doc += [('', '', '', '', '', ''),
            ('[한계]', '사업자번호를 못 붙인 분개장 거래처는 상호로 연결합니다(같은 상호에 번호가 여러 개면 번호 연결 안 함). '
                     '그런 거래처는 계산서만/분개장만 두 줄로 나뉠 수 있으니 거래처목록을 넣어 보완하세요.', '', '', '', ''),
            ('', '신용카드·현금영수증 매출·매입은 목록을 받지 않으므로 신고서 칸(3·14)과 분개장 총액으로만 봅니다.',
             '', '', '', '')]
    result = {'자료현황': pd.DataFrame(doc, columns=['항목', '내용', '비고', '금액', '세액', '설명']),
              '신고기간대사': period_df, '월별대사': mdf}
    if sales_v is not None:
        result['매출거래처대사'] = sales_v
    if buy_v is not None:
        result['매입거래처대사'] = buy_v
    amt_cols = ['신고서', '비교금액', '차이(신고서−비교)', '공급가액', '세액', '분개장 매출계정', '분개장 부가세예수금',
                '분개장 부가세대급금', '공급가액 차이(계산서−분개장)', '세액 차이(계산서−분개장)'] + list(mdf.columns[2:])
    result['_number_format_cols'] = {s: {c: '#,##0' for c in amt_cols} for s in result}
    return result


# =============================================================================
# 4. 분석 레지스트리  {번호: (이름, 함수)}
# =============================================================================
ANALYSIS_REGISTRY: dict = {
    2:  ('거래처비교',      analyze_client_comparison),
    3:  ('벤포드분석',      analyze_benford),
    4:  ('데이터개요',      analyze_data_overview),
    5:  ('계정명리스트',    analyze_account_list),
    6:  ('사원별집계',      analyze_employee_summary),
    7:  ('일자차이분석',    analyze_date_difference),
    8:  ('상대계정분석',    analyze_counterpart),
    9:  ('키워드검색',      analyze_keyword_search),
    10: ('라운드넘버',      analyze_round_numbers),
    11: ('특수관계자분석',  analyze_related_party),
    12: ('자산부채교차',    analyze_asset_liability_cross),
    13: ('매출비용교차',    analyze_revenue_expense_cross),
    14: ('심층분석',        analyze_top_accounts),
    15: ('감사샘플링',      analyze_audit_sampling),
    16: ('헤더확인',        analyze_header_check),
    17: ('거래처분석',      analyze_client_detail),
    18: ('벤포드이탈',      analyze_benford_deviation),
    19: ('월별전계정분석',  analyze_monthly_full_account),
    20: ('잔액증감분석',    analyze_balance_movement),
    21: ('총계정원장',      analyze_general_ledger),
    22: ('은행조회서완전성', analyze_bank_confirmation),
    23: ('계정별상세내역',  analyze_account_transaction_detail),
    24: ('리스완전성',       analyze_lease_completeness),
    25: ('손익월별분析',     analyze_pl_comparison),
    26: ('AI계정별분석_실행', analyze_ai_review),
    27: ('감가상각_평가손익분석', analyze_depreciation_valuation),
    28: ('채권채무조회서',   analyze_confirmation_sampling),
    29: ('부가세신고대사',   analyze_vat_reconciliation),
}

# 결과를 메인 파일이 아닌 별도 파일로 저장하는 task 번호 집합
_SEPARATE_FILE_TASKS = {24}


# =============================================================================
# 5. Task List 읽기
# =============================================================================

def resolve_paths(company_name: str) -> dict:
    company_dir = os.path.join(BASE_DIR, company_name)
    return {
        'company_dir': company_dir,
        'task_list':   os.path.join(company_dir, f'task_list_{company_name}.xlsx'),
        'output':      os.path.join(company_dir, 'results'),
    }

def load_active_tasks(task_list_path: str) -> list:
    if not os.path.isfile(task_list_path):
        raise FileNotFoundError(f'task_list 없음: {task_list_path}')
    xl = pd.ExcelFile(task_list_path)
    df = None
    if TASK_MASTER_SHEET in xl.sheet_names:
        df = pd.read_excel(task_list_path, sheet_name=TASK_MASTER_SHEET)
    else:
        for sh in xl.sheet_names:
            tmp = pd.read_excel(task_list_path, sheet_name=sh)
            if all(any(k in str(c) for c in tmp.columns) for k in ('번호','명','여부')):
                df = tmp; break
    if df is None:
        raise ValueError(f"'분석목록' 시트를 찾을 수 없음: {task_list_path}")

    col_no     = next((c for c in df.columns if '번호' in str(c)), None)
    col_nm     = next((c for c in df.columns if str(c).strip().endswith('명')
                       and '번호' not in str(c) and '설명' not in str(c)), None)
    col_flag   = next((c for c in df.columns if '여부' in str(c)), None)
    col_period = next((c for c in df.columns if '대상' in str(c)), None)
    col_month  = next((c for c in df.columns if '기준월' in str(c) or '종료월' in str(c)), None)
    if not all([col_no, col_nm, col_flag]):
        raise ValueError(f'분석번호/분석명/실행여부 컬럼 없음. 실제 컬럼: {df.columns.tolist()}')

    def _parse_month(val):
        s = str(val).strip().replace('월', '')
        try:
            m = int(float(s))
            return m if 1 <= m <= 12 else None
        except (ValueError, TypeError):
            return None

    flag   = df[col_flag].astype(str).str.strip().str.upper()
    active = df[flag.isin(['Y','O'])].dropna(subset=[col_no])
    tasks  = [
        (int(row[col_no]), str(row[col_nm]).strip(),
         str(row[col_period]).strip() if col_period and str(row[col_period]).strip() not in ('nan', '') else '당기',
         _parse_month(row[col_month]) if col_month else None)
        for _, row in active.iterrows()
    ]
    print(f'  [태스크] {len(tasks)}개: {[f"{n}_{nm}[{p}]" + (f"(~{m}월)" if m else "") for n,nm,p,m in tasks]}')
    return tasks

def load_analysis_params(task_list_path: str, analysis_name: str) -> list:
    xl = pd.ExcelFile(task_list_path)
    # 시트명 공백 normalize 후 매칭 (예: "심층분析 (계정별 Top) " → "심층분析(계정별Top)",
    # "은행조회서 완전성" → "은행조회서완전성" — 중간 공백까지 전부 제거해 비교).
    # 시트 탭에 "02_" 같은 분석번호 접두가 붙어 있어도(2026-09-07 정리 작업) 매칭되도록
    # 앞의 숫자+구분자 접두를 먼저 제거한다.
    def _norm_sheet(s: str) -> str:
        s = re.sub(r'^\d+[_\-\.\s]+', '', str(s))
        return re.sub(r'\s+', '', s)
    norm_map = {_norm_sheet(s): s for s in xl.sheet_names}
    for candidate in [analysis_name, f'{analysis_name}_파라미터']:
        actual = candidate if candidate in xl.sheet_names else norm_map.get(_norm_sheet(candidate))
        if actual is None: continue
        df = pd.read_excel(task_list_path, sheet_name=actual).dropna(how='all')
        # 일부 시트(예: 손익월별분석·거래처분석)는 실제 헤더 행 위에 "※ 사용법 ..." 안내
        # 문구가 한 행 더 들어가 있어, 그 문구가 컬럼명으로 잘못 인식되고 진짜 헤더
        # (계정과목/실행여부 등)가 데이터 첫 행으로 밀리는 경우가 있다(2026-08-31 graphy·
        # sejoong에서 발견). '실행여부' 컬럼이 없는데 첫 데이터 행에 '실행여부' 문자열이
        # 그대로 들어있으면 안내행으로 판단해 헤더를 한 줄 내려 다시 읽는다.
        if '실행여부' not in df.columns and not df.empty and \
                (df.iloc[0].astype(str) == '실행여부').any():
            df = pd.read_excel(task_list_path, sheet_name=actual, header=1).dropna(how='all')
        if '실행여부' in df.columns:
            flag = df['실행여부'].astype(str).str.strip().str.upper()
            df   = df[flag.isin(['Y','O'])].copy()
        params = df.to_dict('records')
        print(f'    └ 파라미터 시트 [{actual}]: {len(params)}행')
        return params
    return [{}]   # 파라미터 시트 없음 → 함수 내 기본값 사용


# =============================================================================
# 6. 결과 저장
# =============================================================================

def load_settings(task_list_path: str) -> dict:
    """task_list settings 시트에서 회사정보(ClientName/StartDate/EndDate 등) 읽기."""
    try:
        xl = pd.ExcelFile(task_list_path)
        if 'settings' not in xl.sheet_names:
            return {}
        df = pd.read_excel(task_list_path, sheet_name='settings', header=None)
        settings = {}
        for _, row in df.iterrows():
            key = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ''
            val = str(row.iloc[1]).strip() if len(row) > 1 and pd.notna(row.iloc[1]) else ''
            if not key or not val or key in ('항목', 'key', 'Key'):
                continue
            # 날짜 형식 정리: '2026-01-01 00:00:00' → '2026-01-01'
            if 'Date' in key or '일자' in key:
                val = val.split(' ')[0].split('T')[0]
            settings[key] = val
        return settings
    except Exception:
        return {}



def _save_lease_completeness_file(results: dict, output_dir: str, company_name: str) -> str:
    """리스완전성검토 결과를 별도 색상 서식 Excel 파일로 저장."""
    from openpyxl.styles import PatternFill, Font, Alignment
    from openpyxl.utils import get_column_letter
    out_path = os.path.join(output_dir, f'리스완전성_{company_name}.xlsx')
    os.makedirs(output_dir, exist_ok=True)
    _FILL = {
        'O': PatternFill('solid', fgColor='C6EFCE'),
        'X': PatternFill('solid', fgColor='FFCCCC'),
        '?': PatternFill('solid', fgColor='FFEB9C'),
    }
    _FONT = {
        'O': Font(bold=True,  color='276221'),
        'X': Font(bold=False, color='9C0006'),
        '?': Font(bold=False, color='7D4E00'),
    }
    col_labels = {'연간_총발생액': '연간 총 발생액', '거래_발생건수': '거래 발생건수', '대표_적요': '대표 적요'}
    col_widths  = {'거래처': 28, '계정과목': 18, '연간 총 발생액': 16,
                   '거래 발생건수': 12, '대표 적요': 45,
                   '리스인식여부(O/X)': 14, '면제검토': 10, '판단근거': 30, '비고': 20}
    with pd.ExcelWriter(out_path, engine='openpyxl') as writer:
        for sheet_name, df in results.items():
            df_out = df.rename(columns=col_labels)
            df_out.to_excel(writer, index=False, sheet_name=sheet_name[:31])
            ws = writer.sheets[sheet_name[:31]]
            hdr_fill = PatternFill('solid', fgColor='D9E1F2')
            for cell in ws[1]:
                cell.font = Font(bold=True)
                cell.fill = hdr_fill
                cell.alignment = Alignment(horizontal='center', vertical='center')
            for ci, cn in enumerate(df_out.columns, start=1):
                ws.column_dimensions[get_column_letter(ci)].width = col_widths.get(cn, 15)
            if '리스인식여부(O/X)' in df_out.columns:
                jc = df_out.columns.get_loc('리스인식여부(O/X)') + 1
                for row_cells in ws.iter_rows(min_row=2, max_row=ws.max_row):
                    val = str(row_cells[jc-1].value or '').strip()
                    if val in _FILL:
                        for cell in row_cells: cell.fill = _FILL[val]
                        row_cells[jc-1].font = _FONT[val]
            if '연간 총 발생액' in df_out.columns:
                ac = df_out.columns.get_loc('연간 총 발생액') + 1
                for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=ac, max_col=ac):
                    for cell in row: cell.number_format = '#,##0'
    # -- 판정기준 시트 추가
    _criteria_rows = [
        {'순서': 0, '기준': '적요 - 비리스 키워드',      '판정': 'X', '예시': '유류/주유/보험료/컨설팅/용역비/구독료 등 (임차료 계정 제외)'},
        {'순서': 1, '기준': '계정과목 - 임차료 포함',     '판정': 'O', '예시': '임차료 계정이면 무조건 리스 인식'},
        {'순서': 2, '기준': '적요 - 리스 키워드',         '판정': 'O', '예시': '임차/임대/사무실/창고/공장/호실/렌트카/렌터카 등'},
        {'순서': 3, '기준': '거래처 - 렌탈/리스 업체',    '판정': 'O', '예시': 'SK매직/코웨이/청호나이스/롯데렌터카/AJ렌터카 등'},
        {'순서': 4, '기준': '차량유지비 + 적요 렌트/렌탈','판정': 'O', '예시': '차량유지비 계정이면서 적요에 렌트/렌탈 포함'},
        {'순서': 5, '기준': '수수료 계정 (키워드 없음)',   '판정': 'X', '예시': '지급수수료 등 - 리스 키워드 미발견'},
        {'순서': 6, '기준': '위 어디에도 해당 없음',       '판정': '?', '예시': '추가 검토 필요'},
    ]
    _criteria_df = pd.DataFrame(_criteria_rows)
    _pf2 = {"O": PatternFill("solid", fgColor="C6EFCE"),
            "X": PatternFill("solid", fgColor="FFCCCC"),
            "?": PatternFill("solid", fgColor="FFEB9C")}
    with pd.ExcelWriter(out_path, engine="openpyxl", mode="a", if_sheet_exists="replace") as _w2:
        _criteria_df.to_excel(_w2, index=False, sheet_name="판정기준")
        _wsc = _w2.sheets["판정기준"]
        _hf2 = PatternFill("solid", fgColor="D9E1F2")
        for _cell in _wsc[1]:
            _cell.font = Font(bold=True); _cell.fill = _hf2
            _cell.alignment = Alignment(horizontal="center", vertical="center")
        _jc2 = _criteria_df.columns.get_loc("판정") + 1
        for _row in _wsc.iter_rows(min_row=2, max_row=_wsc.max_row):
            _v = str(_row[_jc2-1].value or "").strip()
            if _v in _pf2:
                for _c in _row: _c.fill = _pf2[_v]
        _cw2 = {"순서": 8, "기준": 30, "판정": 8, "예시": 65}
        for _ci2, _cn2 in enumerate(_criteria_df.columns, 1):
            _wsc.column_dimensions[get_column_letter(_ci2)].width = _cw2.get(_cn2, 15)
        _nr = _wsc.max_row + 2
        _wsc.cell(_nr, 1).value = "※ 참고"
        _wsc.cell(_nr, 1).font = Font(bold=True)
        _wsc.cell(_nr, 2).value = "판정은 거래처+계정과목+적요 패턴 집계 후 대표 적요(상위 2건) 기준으로 자동 판정합니다."
    print(f'  [리스완전성] 별도 저장: {os.path.relpath(out_path)}')
    return out_path


def save_results(results: dict, output_dir: str, company_name: str,
                 settings: dict = None, out_path: str = None,
                 sheet_prefix_map: dict = None, sheet_final_suffix: dict = None,
                 sheet_end_month: dict = None, sheet_target: dict = None) -> str:
    os.makedirs(output_dir, exist_ok=True)
    if out_path is None:
        out_path = os.path.join(output_dir, f'분석결과_{company_name}.xlsx')

    settings      = settings or {}
    client_name   = settings.get('ClientName', company_name)
    start_date    = settings.get('StartDate', '')
    end_date      = settings.get('EndDate', '')
    header_line1  = f'회사명: {client_name}'
    header_line2  = f'분석기간: {start_date} ~ {end_date}' if start_date else ''

    # 특수 키 사전 추출 (ExcelWriter에 넘기지 않음)
    benford_images = results.pop('_benford_images', None)
    gl_images      = results.pop('_general_ledger_images', None)
    decoder        = results.pop('_암호해독표', None)
    column_notes   = results.pop('_column_notes', None)  # {시트명: {컬럼명: 메모text}}
    legend_rows    = results.pop('_legend_rows', None)   # {시트명: [(항목, 설명), ...]}
    number_formats = results.pop('_number_format_cols', None)  # {시트명: {컬럼명: 서식}}
    side_tables    = results.pop('_side_tables', None)   # {시트명: [DataFrame, ...]} 본표 오른쪽 부가표

    # startrow=2: 1~2행을 비워두고 3행부터 컬럼헤더+데이터 기록
    with pd.ExcelWriter(out_path, engine='openpyxl') as writer:
        for sheet, df in results.items():
            sname = _safe_sheet(sheet)
            if df is None or (isinstance(df, pd.DataFrame) and df.empty):
                pd.DataFrame([['결과 없음']]).to_excel(
                    writer, sheet_name=sname, index=False, header=False, startrow=2)
            elif isinstance(df, pd.DataFrame):
                df.to_excel(writer, sheet_name=sname, index=False, startrow=2)

    # 회사 정보 상단 삽입 + 벤포드 차트 삽입 (openpyxl로 한 번에 처리)
    wb = openpyxl.load_workbook(out_path)
    from openpyxl.styles import Font
    bold = Font(bold=True)
    for ws in wb.worksheets:
        ws.cell(1, 1).value = header_line1
        ws.cell(1, 1).font  = bold
        if header_line2:
            ws.cell(2, 1).value = header_line2
            # 기준월 지정 태스크는 실제 데이터가 그 월까지만 필터링되므로 종료일도 맞춰 표시
            # (2026-10-16 blue sky 발견: 기준월 8인데 분석기간이 12-31로 찍힘)
            # 분석대상이 전체(당기+전기)면 전기 기간도, 전기면 전기 기간만 표시
            # (2026-10-22 blue sky 요청 — 2번 거래처비교에 전기 기간이 안 보임).
            # 기준월 필터는 당기·전기 모두 같은 월까지 자르므로 전기도 1년 전 같은 월로 계산.
            em = (sheet_end_month or {}).get(ws.title)
            target = (sheet_target or {}).get(ws.title, '당기')
            try:
                import calendar
                s = pd.Timestamp(start_date)
                e = pd.Timestamp(end_date)
                if em:
                    e = pd.Timestamp(e.year, em, calendar.monthrange(e.year, em)[1])
                cur = f'{s:%Y-%m-%d} ~ {e:%Y-%m-%d}'
                ps = s - pd.DateOffset(years=1)
                pe = e - pd.DateOffset(years=1)
                pe = pd.Timestamp(pe.year, pe.month, calendar.monthrange(pe.year, pe.month)[1])
                prev = f'{ps:%Y-%m-%d} ~ {pe:%Y-%m-%d}'
                if target == '전체':
                    text = f'분석기간: 당기 {cur} / 전기 {prev}'
                elif target == '전기':
                    text = f'분석기간: 전기 {prev}'
                else:
                    text = f'분석기간: {cur}'
                if em:
                    text += f' (기준월 {em}월)'
                ws.cell(2, 1).value = text
            except (ValueError, TypeError):
                pass

    # 범례(항목|설명) 블록 + 컬럼별 메모(Comment) 삽입 — startrow=2 이므로 헤더는 원래 3행.
    # 범례가 있는 시트는 A/B열에 "항목 | 설명"을 3행부터 세로로 나열하고, 그만큼
    # 실제 헤더+데이터 테이블을 아래로 밀어낸 뒤(먼저 삽입), 이동한 헤더 행에
    # 마우스오버 메모(Comment)를 붙인다(범례 삽입을 먼저 해야 메모가 밀린 헤더를 따라감).
    if column_notes or legend_rows or number_formats:
        from openpyxl.comments import Comment
        label_font = Font(bold=True, size=9)
        desc_font  = Font(size=9, italic=True, color='595959')
        sheets = (set((column_notes or {}).keys()) | set((legend_rows or {}).keys())
                  | set((number_formats or {}).keys()))
        for sheet in sheets:
            sname = _safe_sheet(sheet)
            if sname not in wb.sheetnames:
                continue
            ws = wb[sname]
            rows = (legend_rows or {}).get(sheet) or []
            header_row = 3
            if rows:
                ws.insert_rows(3, len(rows))
                for i, (label, desc) in enumerate(rows):
                    r = 3 + i
                    ws.cell(row=r, column=1, value=label).font = label_font
                    ws.cell(row=r, column=2, value=desc).font  = desc_font
                header_row = 3 + len(rows)

            notes = (column_notes or {}).get(sheet) or {}
            if notes:
                for cell in next(ws.iter_rows(min_row=header_row, max_row=header_row)):
                    note = notes.get(cell.value)
                    if note:
                        cell.comment = Comment(note, '감사자동화')

            fmts = (number_formats or {}).get(sheet) or {}
            if fmts:
                header_cols = {cell.value: cell.column
                               for cell in next(ws.iter_rows(min_row=header_row, max_row=header_row))}
                for col_name, fmt in fmts.items():
                    col_idx = header_cols.get(col_name)
                    if not col_idx:
                        continue
                    for row in ws.iter_rows(min_row=header_row + 1, max_row=ws.max_row,
                                             min_col=col_idx, max_col=col_idx):
                        for cell in row:
                            cell.number_format = fmt

    if side_tables:
        # 본표 오른쪽(마지막 열 + 1칸 띄움)에 부가표를 세로로 쌓는다. 행 삽입을 하지 않아
        # 본표 위치(mapping_list 범위)는 그대로 유지된다. 15번 통계표 산정표 등.
        from openpyxl.styles import PatternFill
        hdr_fill = PatternFill('solid', fgColor='DDEBF7')
        for sheet, tables in side_tables.items():
            sname = _safe_sheet(sheet)
            if sname not in wb.sheetnames:
                continue
            ws = wb[sname]
            col0 = ws.max_column + 2
            r = 3 + len((legend_rows or {}).get(sheet) or [])
            for t in tables:
                for j, c in enumerate(t.columns):
                    cell = ws.cell(row=r, column=col0 + j, value=c)
                    cell.font, cell.fill = bold, hdr_fill
                for vals in t.itertuples(index=False):
                    r += 1
                    for j, v in enumerate(vals):
                        cell = ws.cell(row=r, column=col0 + j, value=v)
                        if isinstance(v, (int, float)) and not isinstance(v, bool):
                            cell.number_format = '#,##0' if abs(v) >= 100 else 'General'
                        if j == 0 and isinstance(v, str) and v.startswith('['):
                            cell.font = bold
                r += 2
            ws.column_dimensions[openpyxl.utils.get_column_letter(col0)].width = 30
            ws.column_dimensions[openpyxl.utils.get_column_letter(col0 + 1)].width = 40

    if benford_images:
        # 이 시점의 시트 탭 이름은 아직 main()에서 넣어준 내부 키("03_계정명_방향",
        # 항상 task_no=03 접두)이지 최종 표시용 이름이 아니다(최종 번호_분석명
        # 접두어 부착은 이 함수 맨 마지막에서 일어남) — 반드시 같은 내부 키
        # 형식으로 재구성해야 찾을 수 있다.
        for _acct, _dir, img_buf in benford_images:
            if not img_buf: continue
            sname = _safe_sheet(f'03_{_acct}_{"차" if _dir == "차변" else "대"}')
            if sname in wb.sheetnames:
                wb[sname].add_image(XLImage(img_buf), 'K4')

    if gl_images:
        from openpyxl.utils import get_column_letter
        # analyze_general_ledger()(21번)가 만든 목록의 sname은 아직 task_no가 안 붙은
        # 원래 이름이다 — 벤포드와 마찬가지로 이 시점 시트 탭은 "21_원래이름" 내부
        # 키이므로 21_을 붙여 재구성해야 찾을 수 있다.
        for sname, img_buf in gl_images:
            if not img_buf: continue
            sname = _safe_sheet(f'21_{sname}')
            if sname not in wb.sheetnames: continue
            col = get_column_letter(wb[sname].max_column + 2)
            wb[sname].add_image(XLImage(img_buf), f'{col}3')

    # 시트 탭 이름에 "분석번호_분석명" 접두어 부착 — 맨 마지막에만 ws.title을
    # 바꾼다(위의 legend_rows·이미지 삽입은 전부 내부 키(ws.title) 기준으로 이미
    # 끝난 뒤라 영향 없음). ws.title(=main()에서 넣어준 내부 키, 항상 "번호_"로
    # 시작해 전역적으로 고유함)이 아니라 sheet_final_suffix에 저장해둔 깨끗한
    # 원래 시트명을 접두어 뒤에 붙인다 — mapping_list의 src_sheet(부분일치로
    # 찾는 resolve_sheet)가 그 깨끗한 이름으로 계속 동작한다(2026-09-09 blue sky
    # 요청, 2026-09-14 계정명_방향 축약 개편). Excel 시트명 31자 제한에 걸리면
    # 접두어 쪽을 줄인다 — 뒤(원래 시트명)를 자르면 mapping_list가 더 이상 못
    # 찾게 되므로 반드시 원래 시트명을 온전히 보존해야 한다.
    if sheet_prefix_map:
        used_titles = {ws.title for ws in wb.worksheets}
        for ws in wb.worksheets:
            prefix = sheet_prefix_map.get(ws.title)
            if not prefix:
                continue
            orig = (sheet_final_suffix or {}).get(ws.title, ws.title)
            # 계정명에 시트명 금지문자가 있으면(daeil '보통예금/농협보조금' 등) openpyxl이
            # ValueError를 낸다 — 내부 키(_safe_sheet)와 같이 금지문자만 삭제(공백은 유지)
            # (2026-12-10). 금지문자 없는 시트명은 그대로라 타사 결과 무영향.
            orig = re.sub(r'[\\/*?:\[\]]', '', str(orig))
            prefix = re.sub(r'[\\/*?:\[\]]', '', str(prefix))
            budget = 31 - len(orig) - 1  # '_' 구분자 1글자
            if budget <= 0:
                continue  # 원래 시트명 자체가 이미 31자 근처 — 접두어 생략, 원본 유지
            new_title = f'{prefix[:budget]}_{orig}'
            if new_title != ws.title and new_title in used_titles:
                base = new_title[:28]
                n = 2
                while f'{base}~{n}' in used_titles:
                    n += 1
                new_title = f'{base}~{n}'
            used_titles.discard(ws.title)
            used_titles.add(new_title)
            ws.title = new_title

    # 실행정보 시트(맨 앞) + 문서속성 — 미니PC/노트북 중 어디서 언제 만든 결과인지
    # 구분용(2026-11-10 blue sky 요청). 분석 시트 A1은 mapping 범위에 포함되는
    # 경우가 많아 건드리지 않고 별도 시트로 둔다.
    try:
        sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'shared_modules'))
        import run_stamp
        stamp = run_stamp.stamp_workbook(wb, f'분석결과 {client_name}')
        info = wb.create_sheet('실행정보', 0)
        rows = [('항목', '내용'),
                ('생성 일시', run_stamp.now_str()),
                ('실행 PC', run_stamp.pc_label()),
                ('회사명', client_name),
                ('분석기간', f'{start_date} ~ {end_date}' if start_date else ''),
                ('분석 시트 수', len(wb.worksheets) - 1)]
        for r in rows:
            info.append(r)
        info.append(())
        info.append(('시트 목록',))
        for ws in wb.worksheets[1:]:
            info.append(('', ws.title))
        for c in info[1]:
            c.font = bold
        info.column_dimensions['A'].width = 14
        info.column_dimensions['B'].width = 45
        for ws in wb.worksheets:  # 여러 탭이 동시 선택(그룹)되지 않도록
            ws.sheet_view.tabSelected = False
        info.sheet_view.tabSelected = True
        wb.active = 0
        print(f'  [실행정보] {stamp}')
    except Exception as e:
        print(f'  [경고] 실행정보 기록 실패(저장은 계속): {e}')

    wb.save(out_path)

    # 암호해독표 → 별도 파일
    if decoder is not None:
        key_path = os.path.join(output_dir, f'암호해독표_{company_name}.xlsx')
        decoder.to_excel(key_path, index=False)
        print(f'  [암호해독표] {key_path}')

    return out_path


# =============================================================================
# 7. 메인
# =============================================================================

def main():
    parser = argparse.ArgumentParser(description='분개장 분석 자동화')
    parser.add_argument('company', nargs='?', help='고객사 이름 (예: sejoong)')
    parser.add_argument('--task', type=int, nargs='+', metavar='N', help='실행할 분석 번호 (예: --task 21  또는  --task 3 8 21)')
    args = parser.parse_args()
    company_name = (args.company or input('고객사 이름: ')).strip()
    if not company_name:
        print('[오류] 고객사 이름이 비어 있습니다.'); sys.exit(1)

    global _COMPANY_DIR
    print(f'\n{"="*60}\n  분개장 분석 자동화 — {company_name}\n{"="*60}')
    paths = resolve_paths(company_name)
    _COMPANY_DIR = paths['company_dir']

    # 1) 태스크 리스트
    try:
        active_tasks = load_active_tasks(paths['task_list'])
    except (FileNotFoundError, ValueError) as e:
        print(f'[오류] {e}'); sys.exit(1)
    if args.task:
        active_tasks = [(n, nm, p, m) for n, nm, p, m in active_tasks if n in args.task]
        print(f'  [필터] --task {args.task} → {len(active_tasks)}개 실행')
    if not active_tasks:
        print('실행할 분석이 없습니다 (Y/O 항목 없음).'); sys.exit(0)

    # 2) 분개장 로드 (회사 폴더에 convert_journal.py가 있으면 원본 변환 먼저)
    _run_company_converter(company_name)
    print('\n[분개장 로드]')
    df = load_data(paths['company_dir'])
    if df is None:
        print('[오류] data/current 또는 data/previous 폴더에 분개장 파일이 없습니다.')
        sys.exit(1)
    df = _apply_company_preprocess(df, company_name)   # 회사별 전용 전처리
    df = _preprocess_df(df)                            # 공통 표준 전처리
    gc = _get_gubun_col(df)
    print(f'  총 {len(df):,}행'
          + (f' (당기: {(df[gc]=="당기").sum():,}건 / 전기: {(df[gc]=="전기").sum():,}건)' if gc else '')
          + f'\n  컬럼: {df.columns.tolist()}')

    # 3) 분석 순차 실행
    print('\n[분석 실행]')
    all_results: dict = {}
    # 시트명 → "분석번호_분석명" 접두어. save_results()가 맨 마지막에 시트 탭
    # 이름에만 덧붙인다(내부 로직은 원래 시트명 그대로 사용하므로 legend_rows·
    # 이미지 삽입 등 기존 코드는 안 건드림) — mapping_list의 src_sheet는 부분
    # 일치(resolve_sheet)로 찾으므로 원래 시트명이 접두어 뒤에 그대로 남아있는 한
    # 기존 mapping_list를 하나도 안 고쳐도 계속 동작한다 (2026-09-09 blue sky 요청 —
    # 분석결과 파일만 봐서는 어떤 분석 번호인지 알기 어렵다는 피드백).
    sheet_prefix_map: dict = {}
    # sheet_prefix_map의 키(all_results/legend_rows 등에서 쓰는 내부 키)는 항상
    # "번호_원래시트명"으로 task_no를 붙여 전역적으로 고유하게 만든다(아래 참고).
    # save_results()가 최종 탭 이름을 만들 때는 이 내부 키가 아니라 여기 저장해둔
    # "원래시트명"(번호 없이 깨끗한 버전)을 접두어 뒤에 붙인다.
    sheet_final_suffix: dict = {}
    sheet_end_month: dict = {}   # 내부 키 → 기준월(분석기간 헤더 표시용)
    sheet_target: dict = {}      # 내부 키 → 분석대상(당기/전기/전체, 분석기간 헤더 표시용)
    for task_no, task_name, 분석대상, end_month in active_tasks:
        if task_no not in ANALYSIS_REGISTRY:
            print(f'  [{task_no:>3}] {task_name:<22} → 등록된 함수 없음 (건너뜀)')
            continue
        _, func = ANALYSIS_REGISTRY[task_no]
        params_list = load_analysis_params(paths['task_list'], task_name)
        # 분석대상(당기/전기/전체)에 따라 df 슬라이싱
        if '구분' in df.columns and 분석대상 in ('당기', '전기'):
            task_df = df[df['구분'] == 분석대상].copy()
        else:
            task_df = df
        # 기준월 필터: task_list 분석목록 시트 '기준월' 열에 숫자(1~12) 기재 시 해당 월까지만 사용
        if end_month and COL_DATE in task_df.columns:
            task_df = task_df[task_df[COL_DATE].dt.month <= end_month].copy()
        period_label = 분석대상 + (f' ~{end_month}월' if end_month else '')
        print(f'  [{task_no:>3}] {task_name} [{period_label} {len(task_df):,}행]', flush=True)
        try:
            result = func(task_df, params_list)
            if task_no in _SEPARATE_FILE_TASKS:
                _save_lease_completeness_file(result, paths['output'], company_name)
                print(f'       → 별도 파일 저장')
            elif isinstance(result, dict):
                # 계정명_방향처럼 시트명을 짧게 정리한 뒤로, 서로 다른 분석(예: 3번
                # 벤포드분석과 8번 상대계정분석이 같은 계정+방향을 각각 분석하면 둘 다
                # "외상매출금_차"를 씀)이 우연히 같은 내부 키를 쓰면 all_results에서
                # 조용히 덮어써 데이터가 통째로 사라지는 사고가 날 수 있다(2026-09-14
                # 시트명 정리 중 실제 발견 — 04번 '요약'과 11번 '요약', 02번과 20번의
                # 같은 계정명 등에서 확인). 내부 키에는 항상 task_no를 붙여 전역적으로
                # 고유하게 만들고(다른 태스크와는 절대 겹칠 수 없음), 실제로 화면에
                # 보일 깨끗한 이름(sname)은 sheet_final_suffix에 따로 기억해뒀다가
                # save_results()가 최종 탭 이름을 지을 때만 사용한다.
                key_map = {}  # 이 태스크 안에서: 원래 sname -> 전역 고유 내부 키
                # _로 시작하는 모든 특수 키(_legend_rows처럼 dict 모양이든,
                # _benford_images처럼 list 모양이든)는 시트가 아니므로 제외 —
                # dict만 걸러내면 list 모양 특수 키가 실수로 "시트"로 취급돼
                # save_results()가 찾는 원래 키 이름이 사라지는 사고가 난다
                # (2026-09-14 실제 발견: _benford_images가 여기 섞여 들어가면서
                # 벤포드 차트 이미지가 전부 빠짐).
                normal_items = [(k, v) for k, v in result.items() if not k.startswith('_')]
                # 분석대상 '전체'인데 결과가 기간별로 나뉜 경우(4번: '전기_' 시트 별도) —
                # 분석기간 헤더도 시트마다 그 기간만 표시한다.
                split_period = (분석대상 == '전체'
                                and any(k.startswith('전기_') for k, _ in normal_items))
                for sname, sub_df in normal_items:
                    internal_key = _safe_sheet(f'{task_no:02d}_{sname}')
                    all_results[internal_key] = sub_df
                    sheet_prefix_map[internal_key] = f'{task_no:02d}_{task_name}'
                    sheet_final_suffix[internal_key] = sname
                    if end_month: sheet_end_month[internal_key] = end_month
                    sheet_target[internal_key] = (
                        ('전기' if sname.startswith('전기_') else '당기') if split_period else 분석대상)
                    key_map[sname] = internal_key
                for skey, sval in result.items():
                    if not skey.startswith('_'):
                        continue
                    if isinstance(sval, dict):
                        # _legend_rows/_column_notes/_number_format_cols 등 시트명→dict
                        # 형태의 특수 키는 안의 시트명 키도 같은 방식(전역 고유 내부 키)
                        # 으로 바꿔줘야 save_results()에서 제대로 찾는다. 태스크마다
                        # 덮어쓰지 않고 병합(여러 분석이 같은 특수 키를 쓸 수 있음).
                        remapped = {key_map.get(k, k): v for k, v in sval.items()}
                        all_results.setdefault(skey, {}).update(remapped)
                    elif isinstance(sval, list):
                        # _benford_images/_general_ledger_images처럼 list 모양인
                        # 특수 키는 원래 키 이름 그대로(재구성 규칙은 save_results()
                        # 쪽에 있음) 이어붙인다.
                        all_results.setdefault(skey, []).extend(sval)
                    else:
                        all_results[skey] = sval
                print(f'       → 시트 {len(normal_items)}개 생성')
            elif isinstance(result, pd.DataFrame):
                # 시트가 1개뿐인 분석은 "번호_분석명"만으로 이미 식별 가능하므로
                # sheet_prefix_map에 넣지 않는다 — 넣으면 save_results()가 원래
                # 시트명(=분석명 그대로)을 뒤에 또 붙여 "번호_분석명_분석명"으로
                # 중복되는 문제가 있었음(예: 10/16/19번).
                sname = _safe_sheet(f'{task_no:02d}_{task_name}')
                all_results[sname] = result
                if end_month: sheet_end_month[sname] = end_month
                sheet_target[sname] = 분석대상
                print(f'       → 시트 1개 생성')
        except Exception as e:
            import traceback
            print(f'       ⚠️ 오류: {e}')
            traceback.print_exc()

    # 4) 결과 저장
    print('\n[결과 저장]')
    settings = load_settings(paths['task_list'])

    # --task 지정 시 별도 파일로 저장 (덮어쓰기 방지)
    partial_out_path = None
    if args.task and active_tasks:
        import datetime as _dt
        _date_str = _dt.datetime.now().strftime('%Y%m%d')
        _non_sep = [(n, nm) for n, nm, p, m in active_tasks if n not in _SEPARATE_FILE_TASKS]
        if _non_sep:
            _parts = []
            for _n, _nm in _non_sep:
                _safe_nm = re.sub(r'[\\/*?:\[\]<>|]', '', _nm)[:12]
                _parts.append(f'{_n}_{_safe_nm}')
            _fname = '_'.join(_parts) + '_' + _date_str + '.xlsx'
            partial_out_path = os.path.join(paths['output'], _fname)

    if all_results:
        out_path = save_results(all_results, paths['output'], company_name, settings,
                                out_path=partial_out_path, sheet_prefix_map=sheet_prefix_map,
                                sheet_final_suffix=sheet_final_suffix,
                                sheet_end_month=sheet_end_month, sheet_target=sheet_target)
        print(f'\n  ✅ 완료: {out_path}')
        print(f'  시트 수: {len(all_results)}개')
    else:
        print('\n  ℹ️ 저장할 결과 없음 (별도 파일 태스크만 실행)')


if __name__ == '__main__':
    main()
