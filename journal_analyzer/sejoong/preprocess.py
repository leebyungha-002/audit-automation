# -*- coding: utf-8 -*-
"""
journal_analyzer/sejoong/preprocess.py
=======================================
sejoong(자체 개발 in-house 회계 프로그램) 분개장 전용 전처리.

문제
----
원본 CSV의 '전표번호' 컬럼이 이미 과학적 표기법 문자열(예: "2.02601E+12")로
정밀도가 소실된 채로 export되어 있다(2026-08-12 발견) — 418,740행 중 서로 다른
전표번호가 6종류로 뭉개진 상태라 전표번호로는 "같은 전표"를 식별할 수 없다.
날짜와 결합해도 복구 불가능한 수준(in-house 시스템에서 내려받아 저장하는
과정에서 이미 깨진 것으로 추정 — 사용자가 업로드 전 수기로 만들던 '회계번호'
컬럼도 단순히 이 손상된 전표번호를 일자와 이어붙인 것이라 손상이 그대로 남음).

해결
----
같은 파일의 '항번호'(전표 내 분개행 순번) 컬럼이 새 전표가 시작될 때마다 1로
리셋되는 패턴을 이용해 전표 경계를 재구성한다.
검증(2026-08-12): 이 방식으로 재구성한 57,291개 전표 전부 차변합계=대변합계로
완전히 대차평형됨을 확인 — 전표번호 없이도 정확한 전표 매칭이 가능함.

main_analyzer.py 호출 규약
--------------------------
함수 시그니처 :  preprocess(df: pd.DataFrame) -> pd.DataFrame
main_analyzer._preprocess_df() 가 이 함수 실행 이후 호출되며, 이미
'전표그룹키' 컬럼이 존재하면 main_analyzer 쪽 기본 생성 로직(전표일자+전표번호)은
건드리지 않고 이 값을 그대로 존중한다.
"""

import os

import openpyxl
import pandas as pd

# main_analyzer.COL_JOURNAL_KEY 와 동일한 값 (순환 임포트 방지를 위해 문자열 직접 사용)
JOURNAL_KEY_COL = '전표그룹키'


# =============================================================================
# 계정별원장 계정명 통일 (2026-12-14 blue sky 요청)
#
#  같은 계정코드인데 원장만 예산(세부) 이름을 계정명으로 써서 4번 TB_TO_GL_TEST에 차이가 났다.
#    53116-01-08: 분개장 '감가상각비'             / 원장 '사용권자산'
#    53112-03-02: 분개장 '여비교통비(시내교통비)' / 원장 '개인차량 유류대'
#  원장 이름을 분개장에 맞춘 '{원본명}_변환.xlsx'를 만든다(엔진은 변환본이 있으면 원본을 안
#  읽는다). 반대로 분개장을 원장에 맞추면 감가상각비가 자산 '사용권자산'(12340-01-00)과
#  섞이므로 하지 않는다. 자산 계정은 코드가 달라 바뀌지 않는다. 원본은 수정하지 않는다.
# =============================================================================
_LEDGER_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'data', 'current')
# (계정과목 코드, 원장 계정과목명) → 분개장 계정명
_LEDGER_RENAME = {
    ('5311601', '사용권자산'): '감가상각비',
    ('5311203', '개인차량 유류대'): '여비교통비(시내교통비)',
}


def _convert_ledger(src: str) -> None:
    out_path = src[:-5] + '_변환.xlsx'
    if os.path.isfile(out_path) and os.path.getmtime(out_path) >= max(
            os.path.getmtime(src), os.path.getmtime(__file__)):
        return
    wb = openpyxl.load_workbook(src, read_only=True)
    out = openpyxl.Workbook(write_only=True)
    counts = {}
    for ws in wb.worksheets:
        ows = out.create_sheet(ws.title)
        for row in ws.iter_rows(values_only=True):
            row = list(row)
            if len(row) > 1:
                key = (str(row[0]).strip(), str(row[1]).strip())
                if key in _LEDGER_RENAME:
                    row[1] = _LEDGER_RENAME[key]
                    counts[key] = counts.get(key, 0) + 1
            ows.append(row)
    wb.close()
    # 저장 도중 중단돼도 깨진 변환본이 남지 않도록 임시 파일에 쓴 뒤 교체
    tmp_path = out_path + '.tmp'
    out.save(tmp_path)
    os.replace(tmp_path, out_path)
    print(f'  [sejoong/preprocess] 계정별원장 계정명 통일: {os.path.basename(out_path)} '
          f'{ {f"{c} {n}": v for (c, n), v in counts.items()} }')


def convert_ledgers() -> None:
    """이름을 바꿀 계정(5xxxx)이 들어 있는 '비용' 원장만 변환한다(자산·부채 원장은 원본 사용)."""
    if not os.path.isdir(_LEDGER_DIR):
        return
    for f in sorted(os.listdir(_LEDGER_DIR)):
        if ('계정별원장' in f and '비용' in f and f.endswith('.xlsx')
                and not f.startswith('~$') and not f.endswith('_변환.xlsx')):
            try:
                _convert_ledger(os.path.join(_LEDGER_DIR, f))
            except Exception as e:  # 원장 변환 실패가 분개장 분석 전체를 막지 않게
                print(f'  [sejoong/preprocess] 계정별원장 변환 실패: {f} — {e}')


def preprocess(df: pd.DataFrame) -> pd.DataFrame:
    convert_ledgers()   # 4번 TB_TO_GL_TEST용 원장 계정명 통일
    df = df.copy()

    # 20번 잔액증감 — (주)세중 정보기술 잔액은 1/1 「정보기술 26년 기초가액 이관_계정명」 전표로
    # 들어오는데 전기명세에도 사업부구분 '정보기술' 행으로 있어 기초+증가 이중계상됐다.
    # blue sky 결정(2026-12-15): 기초는 전기명세 그대로, 이관 전표만 20번 당기증감에서 제외
    # (엔진 COL_OPENING_TRANSFER). 다른 메뉴는 원장 대사를 위해 이 행을 그대로 쓴다.
    if '전표유형' in df.columns:
        df['기초이관'] = df['전표유형'].astype('string').str.contains('기초가액 이관', na=False)
        print(f'  [sejoong/preprocess] 기초가액 이관 전표 표시: {int(df["기초이관"].sum()):,}행 '
              f'(20번 당기증감에서 제외)')

    # 2026-12-15 재수령본부터 전표번호가 13자리 원번호('2026010100001 ', 끝 공백 포함)로 정상 export됨.
    # 원번호 기준 32,063개 전표 전부 대차평형 — 항번호 재구성은 다음 전표가 1이 아닌 항번호로
    # 시작하는 14곳에서 두 전표를 합쳐버리므로, 번호가 정상이면 원번호를 쓴다(엔진이 일자+번호로 키 생성).
    if '전표번호' in df.columns:
        jid = df['전표번호'].astype('string').str.strip()
        df['전표번호'] = jid
        damaged = jid.str.contains('E+', regex=False, na=False).mean() > 0.01
        if not damaged and jid.notna().mean() > 0.99:
            print(f'  [sejoong/preprocess] 전표번호 정상(고유 {jid.nunique():,}개) → 원번호로 전표 구분')
            return df

    # ── 이하: 전표번호가 과학적 표기법으로 손상된 파일(2026-08~12-15 이전 수령본) 대응 ──
    if '항번호' not in df.columns or '전표일자' not in df.columns:
        print('  [sejoong/preprocess] 항번호 또는 전표일자 컬럼 없음 → 전표그룹키 재구성 건너뜀')
        return df

    hang = pd.to_numeric(df['항번호'], errors='coerce')
    voucher_seq = (hang == 1).cumsum()

    date_num = pd.to_numeric(df['전표일자'], errors='coerce')
    if date_num.notna().mean() > 0.5:
        date_str = date_num.fillna(0).astype('int64').astype(str)
    else:
        date_str = df['전표일자'].astype(str).str.strip()

    df[JOURNAL_KEY_COL] = date_str + '_V' + voucher_seq.astype(str)
    print(f'  [sejoong/preprocess] 항번호 리셋 기반 전표그룹키 재구성 완료 '
          f'(전표번호 손상 대응, 재구성된 전표 수: {int(voucher_seq.max())})')

    return df
