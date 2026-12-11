#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
dae_il(daeil) 이자비용 적정성 분석 입력 파일 생성 (2026-12-11)

실행: python account_analyzer/interest_analyzer/dae_il/build_input.py
      → python account_analyzer/interest_analyzer/interest_expense_analysis.py dae_il

원천: journal_analyzer/daeil/data/current/의 당기 계정별원장(원본, _변환본 아님)
      + 당기 분개장(기말일 = 마지막 전표일자)

daeil 원장은 jymts와 달리 장기차입금이 대출별 계정(코드 293xx)으로 이미 나뉘어 있다 →
원장 시트 1개 = 입력 시트 1개로 그대로 옮긴다(전기이월 행 포함, 월계/누계 행 제외).
  - 차입금 시트: 코드 293xx 전부 + 260xx 중 이름에 '차입' + 26400 유동성장기부채
  - 단기차입금(26000)·유동성장기부채(26400)는 여러 대출/할부가 섞인 계정 합계 시트
이자비용(93100) 거래처의 대출번호(끝자리 숫자)로 이자를 차입금 시트에 배정해 비고에 표시.
배정 안 되는 대출(원장에 대출별 시트가 없는 단기차입 등)은 빈 시트로 만든다 —
기초잔액은 감사인이 차입금 명세로 입력(이때 단기차입금 합계 시트와 이중계상 주의).

출력 (interest_analyzer/dae_il/input/):
  차입금현황.xlsx — 매번 다시 만듦(원장에서 파생)
  이자율설정.xlsx — '이자율' 시트: 감사인 입력값(연이자율·기초잔액·비고) 보존, 새 차입금 행만 추가
                    '설정' 시트: 기초일·기말일·원장기초잔액합계를 원장에서 매번 다시 씀
"""
import os
import re
import sys

import openpyxl
import pandas as pd

_DIR = os.path.dirname(os.path.abspath(__file__))
_REPO = os.path.abspath(os.path.join(_DIR, '..', '..', '..'))
_JOURNAL_DATA = os.path.join(_REPO, 'journal_analyzer', 'daeil', 'data', 'current')
_INPUT_DIR = os.path.join(_DIR, 'input')
_INTEREST_CODE = 93100
_INTEREST_SHEET = '이자비용'
_COLS = ['계정과목', '날짜', '적요란', '코드', '거래처', '차변', '대변']
_LOAN_NO_RE = re.compile(r'-?(\d{4,6})\)?\s*$')   # '…-03347' / '운전자금463396(29339)'의 대출번호
_RATE_RE = re.compile(r'(\d{1,2}\.\d{1,3})\s*%')


def _find(must: str) -> str:
    for f in sorted(os.listdir(_JOURNAL_DATA)):
        if (not f.startswith('~$') and f.endswith('.xlsx') and '_변환' not in f
                and f.startswith('당기') and must in f):
            return os.path.join(_JOURNAL_DATA, f)
    raise FileNotFoundError(f'{_JOURNAL_DATA}에 당기 {must} 파일 없음')


def _split_title(title: str) -> tuple:
    """'115_기업 시설자금-03347(29362)' → ('기업 시설자금-03347', 29362)"""
    m = re.match(r'^\d+_(.*)\((\d+)\)$', title.strip())
    return (m.group(1).strip(), int(m.group(2))) if m else (title.strip(), 0)


def _is_loan(name: str, code: int) -> bool:
    return 29300 <= code < 29400 or code == 26400 or (26000 <= code < 26100 and '차입' in name)


def _loan_no(text) -> str:
    """대출번호 = 이름 끝 4~6자리 숫자. 계정코드 괄호는 미리 떼고 넘긴다."""
    m = _LOAN_NO_RE.search(str(text or ''))
    return m.group(1) if m else ''


def _sheet_name(name: str, used: set) -> str:
    name = re.sub(r'[\\/*?:\[\]]', ' ', name).strip()[:31]
    base, i = name, 2
    while name in used or name == _INTEREST_SHEET:
        name = f'{base[:28]}_{i}'
        i += 1
    used.add(name)
    return name


def _read_ledger_rows(ws, year: int, acct: str) -> list:
    """원장 시트 → _COLS 행 목록. 전기이월은 날짜 None으로 유지, 월계/누계는 제외."""
    rows = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        date, desc, code, client, dr, cr = (list(r) + [None] * 6)[:6]
        if not date:
            if '전기이월' in re.sub(r'\s', '', str(desc or '')):
                rows.append([acct, None, '전기이월', None, None, dr or None, cr or None])
            continue
        d = pd.Timestamp(f'{year}-{str(date).strip()}')
        rows.append([acct, d, desc, code or None, client or None, dr or None, cr or None])
    return rows


def main() -> int:
    ledger = _find('계정별원장')
    journal = _find('분개장')
    jd = pd.read_excel(journal, usecols=lambda c: str(c).strip() in ('일자', '전표일자'))
    period_end = pd.to_datetime(jd.iloc[:, 0], errors='coerce').max().normalize()
    year = period_end.year
    period_start = pd.Timestamp(year=year, month=1, day=1)
    print(f'원장: {os.path.basename(ledger)}\n기간: {period_start:%Y-%m-%d} ~ {period_end:%Y-%m-%d} (분개장 마지막 전표일)')

    wb = openpyxl.load_workbook(ledger, read_only=True, data_only=True)
    loans, interest = [], []          # loans: {'sheet','acct','rows','nos','interest','rates'}
    used = set()
    for ws in wb.worksheets:
        name, code = _split_title(ws.title)
        if code == _INTEREST_CODE:
            interest = _read_ledger_rows(ws, year, name)
        elif _is_loan(name, code):
            rows = _read_ledger_rows(ws, year, name)
            nos = {n for n in [_loan_no(name)] + [_loan_no(r[4]) for r in rows] if n}
            rates = [m for r in rows for m in _RATE_RE.findall(str(r[2] or ''))]
            loans.append({'sheet': _sheet_name(f'{name}({code})', used), 'acct': name, 'rows': rows,
                          'nos': nos, 'interest': 0, 'rates': rates, 'ledger': True})
    wb.close()
    if not interest:
        print('[경고] 원장에 이자비용(93100) 시트가 없습니다.')

    # 이자비용 → 대출번호로 차입금 배정. 배정 안 되면 거래처별 빈 시트 생성
    # 보조 키: 번호 뗀 거래처명 — 원장 거래처엔 번호가 없고 이자 거래처엔 있는 경우
    # (예: 차입 '농협/일반자금대출' ↔ 이자 '농협/일반자금대출-531821')
    def _client_key(c) -> str:
        return re.sub(r'[\s\-]', '', _LOAN_NO_RE.sub('', str(c or '')))

    by_no, by_client = {}, {}
    for ln in loans:
        for n in ln['nos']:
            by_no.setdefault(n, ln)
        for r in ln['rows']:
            if r[4] and not _loan_no(r[4]):
                by_client.setdefault(_client_key(r[4]), ln)
    for r in interest:
        if r[1] is None:
            continue
        client, amt = r[4] or '', (r[5] or 0) - (r[6] or 0)
        no = _loan_no(client)
        ln = by_no.get(no) if no else None
        if ln is None and client:
            ln = by_client.get(_client_key(client))
        if ln is None:
            key = no or client.strip() or '(거래처 없음)'
            ln = next((x for x in loans if not x['ledger'] and x['key'] == key), None)
            if ln is None:
                ln = {'sheet': _sheet_name(client.strip() or '거래처없음', used), 'acct': '', 'rows': [],
                      'nos': {no} if no else set(), 'interest': 0, 'rates': [], 'ledger': False,
                      'key': key}
                loans.append(ln)
                if no:
                    by_no[no] = ln
        ln['interest'] += amt
        ln['rates'] += _RATE_RE.findall(str(r[2] or ''))

    os.makedirs(_INPUT_DIR, exist_ok=True)
    out = os.path.join(_INPUT_DIR, '차입금현황.xlsx')
    with pd.ExcelWriter(out, engine='openpyxl') as w:
        for ln in loans:
            pd.DataFrame(ln['rows'], columns=_COLS).to_excel(w, sheet_name=ln['sheet'], index=False)
        pd.DataFrame(interest, columns=_COLS).to_excel(w, sheet_name=_INTEREST_SHEET, index=False)

    # 검증: 배정 이자 합계 = 원장 이자비용 합계
    total_int = sum((r[5] or 0) - (r[6] or 0) for r in interest if r[1] is not None)
    assigned = sum(ln['interest'] for ln in loans)
    ledger_open = sum((r[6] or 0) - (r[5] or 0) for ln in loans if ln['ledger']
                      for r in ln['rows'] if r[1] is None)
    n_led = sum(ln['ledger'] for ln in loans)
    print(f'저장: {out}\n  원장 차입금 시트 {n_led}개 + 이자만 있는 대출 {len(loans) - n_led}개, '
          f'이자비용 {total_int:,.0f} (배정 {assigned:,.0f}{" 일치" if abs(total_int - assigned) < 1 else " 불일치!"})')
    print(f'  원장 차입금 기초잔액 합계 {ledger_open:,.0f}')

    # 이자율설정: 이자율 시트는 입력값 보존 + 새 행 추가, 설정 시트는 매번 다시 씀
    settings = os.path.join(_INPUT_DIR, '이자율설정.xlsx')
    new_rows = [{
        '차입금명': ln['sheet'], '연이자율': None, '기초잔액': None,
        '참고이율(적요)': ', '.join(dict.fromkeys(ln['rates'])) or None,
        '비고': ((f"원장 시트: {ln['acct']}" if ln['ledger']
                 else '원장에 대출별 시트 없음(이자만) — 기초잔액 입력, 단기차입금/유동성장기부채 합계 시트와 이중계상 주의')
               + f" / 당기 이자비용 {ln['interest']:,.0f}"),
    } for ln in loans]
    if os.path.exists(settings):
        old = pd.read_excel(settings, sheet_name='이자율')
        have = set(old['차입금명'].astype(str).str.strip())
        add = [r for r in new_rows if r['차입금명'] not in have]
        stale = sorted(have - {r['차입금명'] for r in new_rows} - {'nan'})
        rate_df = pd.concat([old, pd.DataFrame(add)], ignore_index=True) if add else old
        print(f'이자율설정.xlsx 있음 — 입력값 보존, 새 차입금 {len(add)}행 추가'
              + (f'\n  [경고] 차입금현황에 없는 행(반영 안 됨, 확인 후 삭제): {stale}' if stale else ''))
    else:
        rate_df = pd.DataFrame(new_rows)
    with pd.ExcelWriter(settings, engine='openpyxl') as w:
        rate_df.to_excel(w, sheet_name='이자율', index=False)
        pd.DataFrame([
            {'항목': '기초일', '값': period_start.to_pydatetime(), '비고': None},
            {'항목': '기말일', '값': period_end.to_pydatetime(), '비고': '당기 분개장 마지막 전표일'},
            {'항목': '원장기초잔액합계', '값': ledger_open,
             '비고': '원장 차입금 시트 전기이월 합계 — 이자만 있는 대출에 기초잔액을 넣으면 차이 발생(이중계상 점검)'},
        ]).to_excel(w, sheet_name='설정', index=False)
    print(f'저장: {settings} — 연이자율(필수)·기초잔액(이자만 있는 대출)을 차입금 명세 보고 입력하세요')
    return 0


if __name__ == '__main__':
    sys.exit(main())
