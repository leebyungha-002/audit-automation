# -*- coding: utf-8 -*-
"""
journal_analyzer/daeil/preprocess.py
====================================
daeil 회사 전용 분개장 전처리 모듈 (2026-12-10 blue sky 요청).

당기(fy2026) 분개장의 전표번호는 '00001', '50001'처럼 날마다 1부터 다시 시작하는
일별 순번이라 전표번호만으로 묶으면 서로 다른 날의 전표가 한 전표로 합쳐진다
(448종 중 330종이 여러 날짜에 재사용됨). 전기(fy2025) 분개장은 이미
'2025010100001'(일자 8자리 + 전표번호 5자리) 형식이므로, 당기도 같은 형식으로 맞춘다.

  일자 2026-01-01, 전표번호 00001  ->  전표번호 '2026010100001'

- 이미 일자가 붙은 13자리 번호(전기 파일)는 그대로 둔다.
- 일자나 전표번호가 비어 있는 행(파일 끝 합계행 등)은 건드리지 않는다.
- 원본 엑셀 파일은 수정하지 않고, 분석용 DataFrame만 바꾼다.

호출 시점: main_analyzer.py 의 load_data() 직후, 공통 전처리(_preprocess_df) 이전.
"""

import os
import re
import sys

import openpyxl
import pandas as pd

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')

_DATE_COLS = ('전표일자', '일자')   # 원본은 '일자'(공통 전처리에서 전표일자로 바뀜)
_JID_COL = '전표번호'
_JID_WIDTH = 5                       # 당기 원본 전표번호 자릿수(00001)


def _normalize_jid(ser: pd.Series) -> pd.Series:
    """'1', '1.0', 1.0, '00001' 등을 '00001' 형식 문자열로 통일. 빈 값은 ''."""
    s = ser.astype('string').str.strip().fillna('')
    s = s.str.replace(r'\.0+$', '', regex=True)
    is_num = s.str.fullmatch(r'\d+')
    s = s.where(~is_num.fillna(False), s.str.zfill(_JID_WIDTH))
    return s


def _combine_date_jid(df: pd.DataFrame) -> pd.DataFrame:
    date_col = next((c for c in _DATE_COLS if c in df.columns), None)
    if date_col is None or _JID_COL not in df.columns:
        print(f'  [daeil/preprocess] 일자/전표번호 컬럼 없음 → 전표번호 결합 건너뜀 '
              f'(컬럼: {list(df.columns)[:6]})')
        return df

    df = df.copy()
    jid = _normalize_jid(df[_JID_COL])
    d = pd.to_datetime(df[date_col], errors='coerce', format='mixed').dt.strftime('%Y%m%d')

    already = jid.str.fullmatch(r'\d{8}\d+') & (jid.str.len() > _JID_WIDTH)
    need = jid.ne('') & d.notna() & ~already.fillna(False)

    new_jid = jid.copy()
    new_jid[need] = d[need] + jid[need]
    blank = jid.eq('')
    df[_JID_COL] = new_jid.astype(object).where(~blank, None)

    # 검증: 결합 후 전표마다 차대변이 맞는지, 번호가 여러 날짜에 걸치지 않는지
    msg = f'  [daeil/preprocess] 전표번호에 일자 결합: {int(need.sum()):,}행'
    if need.any():
        msg += f' (샘플 {df.loc[need, _JID_COL].head(2).tolist()})'
    print(msg)

    valid = ~blank & d.notna()
    if valid.any():
        span = df.loc[valid].groupby(_JID_COL)[date_col].nunique()
        n_multi = int((span > 1).sum())
        dr = pd.to_numeric(df.get('차변'), errors='coerce') if '차변' in df.columns else None
        cr = pd.to_numeric(df.get('대변'), errors='coerce') if '대변' in df.columns else None
        n_unbal = 0
        if dr is not None and cr is not None:
            bal = (dr.fillna(0) - cr.fillna(0))[valid].groupby(df.loc[valid, _JID_COL]).sum()
            n_unbal = int((bal.abs() > 0.5).sum())
        print(f'  [daeil/preprocess] 검증: 전표 {len(span):,}개, 여러 날짜에 걸친 번호 '
              f'{n_multi}개, 대차불일치 전표 {n_unbal}개')
    return df


# =============================================================================
# 계정별원장 시트명에 (제)/(판) 부착 (2026-12-10 blue sky 요청)
#
#  분개장은 '임금 (제)', '복리후생비 (판)'처럼 제조/판관 구분을 붙여 쓰는데, 원장 시트명은
#  '139_임금(50400)'처럼 구분이 없어 4번 TB_TO_GL_TEST에서 계정이 서로 안 맞았다.
#  계정코드 5xxxx → (제), 8xxxx → (판)을 붙인 '{원본명}_변환.xlsx'를 만든다
#  (예: '139_임금(50400)' → '139_임금(제)(50400)'). 엔진은 변환본이 있으면 원본을 안 읽는다.
#  원본·이 파일이 안 바뀌었으면 재생성하지 않는다. 원본 파일은 수정하지 않는다.
# =============================================================================
_DIR = os.path.dirname(os.path.abspath(__file__))
_LEDGER_DIRS = [os.path.join(_DIR, 'data', 'current'), os.path.join(_DIR, 'data', 'previous')]
_SHEET_RE = re.compile(r'^(\d+_)(.*?)\((\d+)\)\s*$')
_SUFFIX_BY_CODE = (('5', '(제)'), ('8', '(판)'))


def _ledger_sources() -> list:
    out = []
    for d in _LEDGER_DIRS:
        if os.path.isdir(d):
            out += [os.path.join(d, f) for f in sorted(os.listdir(d))
                    if f.endswith('.xlsx') and '계정별원장' in f
                    and not f.startswith('~$') and not f.endswith('_변환.xlsx')]
    return out


# '장 기 미 지 급 금', '예 수 금 /장기저축', '토 지 재 평 가 차 익'처럼 한 글자씩 띄운
# 계정명을 붙여 쓴다(2026-12-10). 한 글자 한글이 3개 이상 공백으로 이어진 구간만 대상 —
# '임금 자원회수시설', '보통예금 하나' 같은 일반 띄어쓰기는 그대로.
_SPACED_RE = re.compile(r'(?<![가-힣])(?:[가-힣] +){2,}[가-힣](?![가-힣])')


def _unspace_name(s):
    if not isinstance(s, str):
        return s
    return _SPACED_RE.sub(lambda m: m.group(0).replace(' ', ''), s)


def _new_sheet_name(sn: str) -> str:
    m = _SHEET_RE.match(sn)
    if not m:
        return sn
    prefix, name, code = m.group(1), _unspace_name(m.group(2)).rstrip(), m.group(3)
    name = re.sub(r' {2,}', ' ', name)
    suffix = next((s for head, s in _SUFFIX_BY_CODE if code.startswith(head) and len(code) == 5), None)
    if suffix is None or name.replace(' ', '').endswith(suffix):
        new = f'{prefix}{name}({code})'
        return new if len(new) <= 31 else sn
    new = f'{prefix}{name}{suffix}({code})'
    return new if len(new) <= 31 else f'{prefix}{name}{suffix}'[:31]


def _convert_ledger(src: str) -> None:
    out_path = src[:-5] + '_변환.xlsx'
    if os.path.isfile(out_path) and os.path.getmtime(out_path) >= max(os.path.getmtime(src),
                                                                     os.path.getmtime(__file__)):
        return
    wb = openpyxl.load_workbook(src)
    renamed = []
    for ws in wb.worksheets:
        new = _new_sheet_name(ws.title)
        if new != ws.title:
            renamed.append((ws.title, new))
            ws.title = new
    wb.save(out_path)
    wb.close()
    print(f'  [daeil/preprocess] 계정별원장 변환: {os.path.basename(src)} → '
          f'{os.path.basename(out_path)} ((제)/(판) 부착 {len(renamed)}개 시트, '
          f'예 {renamed[:2]})')


def convert_ledgers() -> None:
    for src in _ledger_sources():
        try:
            _convert_ledger(src)
        except Exception as e:  # 원장 변환 실패가 분개장 분석 전체를 막지 않게
            print(f'  [daeil/preprocess] 계정별원장 변환 실패: {os.path.basename(src)} — {e}')


def preprocess(df: pd.DataFrame) -> pd.DataFrame:
    """main_analyzer.py 가 동적으로 호출하는 진입점."""
    convert_ledgers()   # 4번 TB_TO_GL_TEST 등용 원장 시트명 (제)/(판) 부착
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    for col in ('계정과목', '계정명'):
        if col in df.columns:
            before = df[col]
            df[col] = before.map(_unspace_name)
            changed = sorted(before[before.ne(df[col]) & before.notna()].astype(str).unique())
            if changed:
                print(f'  [daeil/preprocess] 띄어쓴 계정명 붙임: {changed}')
    return _combine_date_jid(df)
