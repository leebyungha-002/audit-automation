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

import sys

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


def preprocess(df: pd.DataFrame) -> pd.DataFrame:
    """main_analyzer.py 가 동적으로 호출하는 진입점."""
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    return _combine_date_jid(df)
