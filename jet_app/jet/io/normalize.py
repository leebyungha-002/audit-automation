# -*- coding: utf-8 -*-
"""엔진 출력 → JET 표준 라인 테이블 (분개장 1행 = 1라인).

표준 열:
  voucher_key(엔진 전표그룹키 — 회사 전처리가 만든 키를 그대로 씀), date, voucher_no, src_row,
  acct_code, acct_name, acct_detail(원래 계정명·세목), debit, credit, amount, is_negative,
  memo, vendor + 선택 열(entered_by, entered_at, approved_by, voucher_type)
판정용 debit/credit은 음수를 반대편으로 옮긴 값이다(음수 차변 → 대변). 원래 음수였는지는 is_negative.
"""
import re

import numpy as np
import pandas as pd

# 선택 열 동의어 — 위에서부터 먼저 찾은 열을 쓴다
OPTIONAL_SYNONYMS = {
    'entered_by': ['작성자코드', '작성자', '작성자명', '입력자', '입력사원', '기표자', '등록자'],
    'entered_at': ['입력일시', '작성일시', '등록일시', '작성일', '작성일자', '입력일', '입력일자', '등록일', '등록일자'],
    'approved_by': ['승인자', '승인자명', '결재자'],
    'voucher_type': ['전표유형명', '전표유형', '전표구분'],
}
_CODE_COLS = ['상위계정코드', '계정과목코드', '계정코드', '코드']   # 상위계정이 있으면 그 단위로 본다
_NAME_COLS = ['상위계정명']
_CODE_IN_NAME = re.compile(r'^\s*[\[(]\s*(\d{3,})\s*[\])]\s*(.*?)\s*$|^\s*(\d{3,})\s+(.*?)\s*$')
# 분개가 아닌 행(합계·이월 등) — 계정명·적요·전표번호가 정확히 이 값이면 제외
_NON_ENTRY = {'합계', '총합계', '소계', '월계', '누계', '전기이월', '차기이월', '전월이월', '차월이월', '이월'}


def _clean(s: pd.Series) -> pd.Series:
    return s.fillna('').astype(str).str.strip()


def _code_str(s: pd.Series) -> pd.Series:
    """숫자로 읽힌 코드(1030000.0)를 문자열 '1030000'으로."""
    out = _clean(s)
    return out.str.replace(r'\.0$', '', regex=True)


def _is_account_code_col(codes: pd.Series, names: pd.Series) -> bool:
    """계정코드 열인지: 비어 있지 않고, 계정명 1개당 코드가 사실상 1개여야 한다.

    더존 분개장의 '코드' 열은 거래처코드라 계정 하나에 코드가 수십 개 붙는다(graphy 평균 58개,
    2026-12-22 발견 — 거래처코드가 계정코드로 쓰여 계정그룹·시나리오가 틀어졌다).
    """
    c = _clean(codes)
    if not c.ne('').any():
        return False
    per_name = pd.DataFrame({'n': names, 'c': c})[c != ''].groupby('n')['c'].nunique()
    return per_name.mean() <= 1.2


def _split_code_name(names: pd.Series) -> tuple:
    m = names.str.extract(_CODE_IN_NAME).astype(object)
    code = m[0].combine_first(m[2]).fillna('').astype(str)
    name = m[1].combine_first(m[3])
    name = name.where(code != '', names)
    return code, name


def normalize(df: pd.DataFrame, meta: dict) -> tuple:
    """(표준 테이블, 정리 보고 dict)."""
    report = {'원본 라인 수': len(df)}
    out = pd.DataFrame(index=df.index)
    out['src_row'] = df.index + 1                      # 당기 분개장 안의 순번(1부터)
    out['voucher_key'] = _clean(df[meta['key_col']])
    out['date'] = pd.to_datetime(df[meta['date_col']], errors='coerce')
    out['voucher_no'] = _clean(df[meta['no_col']])

    raw_name = _clean(df[meta['acct_col']])
    out['acct_detail'] = raw_name
    code_col = next((c for c in _CODE_COLS if c in df.columns and _is_account_code_col(df[c], raw_name)), None)
    name_col = next((c for c in _NAME_COLS if c in df.columns and _clean(df[c]).ne('').any()), None)
    # 상위계정명이 일부 행(세목)에만 있는 회사(brantree: [10301]보통예금 → [10300]보통예금)는
    # 빈 행에 원래 계정명을 쓴다. ds-eco처럼 모든 행에 채워져 있으면 종전과 같다.
    base_name = raw_name.where(_clean(df[name_col]) == '', _clean(df[name_col])) if name_col else raw_name
    split_code, split_name = _split_code_name(base_name)
    out['acct_code'] = _code_str(df[code_col]) if code_col else split_code
    # 계정명에 붙은 [코드]는 떼어낸다(코드 열이 따로 있어도 같음)
    out['acct_name'] = split_name
    report['계정 기준'] = (f'{name_col or meta["acct_col"]} ({code_col})' if code_col
                       else f'{meta["acct_col"]} (계정명 안의 코드)' if (split_code != '').any()
                       else f'{meta["acct_col"]} (코드 없음)')

    d = pd.to_numeric(df[meta['debit_col']], errors='coerce').fillna(0.0)
    c = pd.to_numeric(df[meta['credit_col']], errors='coerce').fillna(0.0)
    neg_d, neg_c = d < 0, c < 0
    out['debit'] = np.where(neg_d, 0.0, d) + np.where(neg_c, -c, 0.0)
    out['credit'] = np.where(neg_c, 0.0, c) + np.where(neg_d, -d, 0.0)
    out['amount'] = out['debit'] + out['credit']
    out['is_negative'] = neg_d | neg_c
    out['memo'] = _clean(df[meta['memo_col']]) if meta['memo_col'] in df.columns else ''
    out['vendor'] = _clean(df[meta['vendor_col']]) if meta['vendor_col'] in df.columns else ''

    found = {}
    for std, names in OPTIONAL_SYNONYMS.items():
        col = next((n for n in names if n in df.columns and df[n].notna().any()), None)
        if col:
            found[std] = col
            ser = df[col]
            if std == 'entered_at':
                out[std] = pd.to_datetime(ser, errors='coerce')
            else:
                out[std] = _clean(ser).str.replace(r'\s+', '', regex=True)
    report['선택 열'] = found

    # 분개가 아닌 행 제거
    norm_name = out['acct_name'].str.replace(r'[\s\[\]<>()]', '', regex=True)
    norm_memo = out['memo'].str.replace(r'[\s\[\]<>()]', '', regex=True)
    norm_no = out['voucher_no'].str.replace(r'[\s\[\]<>()]', '', regex=True)
    non_entry = norm_name.isin(_NON_ENTRY) | norm_memo.isin(_NON_ENTRY) | norm_no.isin(_NON_ENTRY)
    no_date = out['date'].isna()
    no_key = out['voucher_key'].eq('')
    drop = non_entry | no_date | no_key
    report['제외: 합계·이월 행'] = int(non_entry.sum())
    report['제외: 일자 없음'] = int((no_date & ~non_entry).sum())
    report['제외: 전표키 없음'] = int((no_key & ~non_entry & ~no_date).sum())
    out = out[~drop].reset_index(drop=True)
    report['표준 라인 수'] = len(out)
    report['전표 수'] = out['voucher_key'].nunique()
    report['금액 0 라인'] = int((out['amount'] == 0).sum())
    report['음수 금액 라인'] = int(out['is_negative'].sum())
    return out, report
