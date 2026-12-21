# -*- coding: utf-8 -*-
import os
import sys

import pandas as pd
import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

META = {'date_col': '전표일자', 'no_col': '전표번호', 'key_col': '전표그룹키', 'acct_col': '계정명',
        'vendor_col': '거래처명', 'memo_col': '적요', 'debit_col': '차변', 'credit_col': '대변'}


def engine_frame(rows):
    """엔진(_preprocess_df) 출력과 같은 모양의 합성 분개장. rows: (일자, 번호, 계정명, 차변, 대변, 적요)."""
    df = pd.DataFrame(rows, columns=['전표일자', '전표번호', '계정명', '차변', '대변', '적요'])
    df['전표일자'] = pd.to_datetime(df['전표일자'])
    df['거래처명'] = '거래처A'
    df['전표그룹키'] = df['전표일자'].dt.strftime('%Y%m%d').fillna('nodate') + '_' + df['전표번호'].astype(str)
    return df


@pytest.fixture
def meta():
    return dict(META)
