# -*- coding: utf-8 -*-
"""합성 분개장 생성기 — 회사 자료 없이 앱을 끝까지 돌려 보거나 테스트할 때 쓴다.

  python tests/make_synthetic.py [출력 루트]     (기본: jet_app/samples)
  → <루트>/synthetic/data/current/당기_합성_분개장.xlsx
  → python -m jet run --root <루트> --company synthetic --materiality 1000000000

정상 거래(매출·회수·매입·지급·경비·급여·원가대체 1년치)에 이상 전표를 심는다(PLANTED).
전표번호는 날마다 1부터 다시 시작하고, 심은 전표는 901번부터 쓴다.
"""
import os
import random
import sys

import pandas as pd

MATERIALITY = 1_000_000_000      # 추출 하한 50,000,000 / 전결 한도 기본 10,000,000
PERIOD_END = '2026-12-31'

AR, SALES, VAT_OUT, VAT_IN = '[10800]외상매출금', '[40100]상품매출', '[25500]부가세예수금', '[13500]부가세대급금'
CASH, AP, ACC, WH = '[10300]보통예금', '[25100]외상매입금', '[25300]미지급금', '[25400]예수금'
INV, COGS, PAY = '[15300]원재료', '[45100]상품매출원가', '[80200]직원급여'
EXP = ['[81100]복리후생비', '[81400]통신비', '[83000]소모품비', '[83100]지급수수료']

# 시나리오 → (일자, 번호, [(계정, 차변, 대변, 거래처)], 적요)
PLANTED = {
    'A01': [('2026-12-28', 901, [(EXP[0], 80_000_000, 0, '행사대행'), (ACC, 0, 80_000_000, '행사대행')], '연말 성과 행사비')],
    'A05': [('2026-06-15', 901, [(EXP[3], 60_000_000, 0, '컨설팅사'), (CASH, 0, 60_000_000, '국민은행')], '오류 정정')],
    'A07': [('2026-05-12', 901, [(EXP[1], -500_000, 0, '통신사'), (ACC, 0, -500_000, '통신사')], '통신비 취소분')],
    'A13': [(d, 901, [(EXP[2], 9_500_000, 0, '사무용품'), (CASH, 0, 9_500_000, '국민은행')], '사무용 가구 구입')
            for d in ('2026-03-03', '2026-03-17')],
    'B01': [('2026-07-07', 901, [(EXP[0], 5_000_000, 0, '고객01'), (SALES, 0, 5_000_000, '고객01')], '견본품 제공')],
    'C08': [('2026-09-20', 901, [(EXP[3], 7_000_000, 0, '법무법인'), (CASH, 0, 7_000_000, '국민은행')], '소송 합의금')],
    'D01': [('2026-08-08', 901, [('[20600]기계장치', 20_000_000, 0, '설비업체'), ('[82000]수선비', 0, 20_000_000, '설비업체')],
             '수선비 자산 대체')],
    'E02': [('2026-09-09', 901, [('[26000]단기차입금', 30_000_000, 0, '하나은행'), (ACC, 0, 30_000_000, '하나은행')],
             '차입금 대체')],
    'E09': [(d, 901, [(ACC, 4_000_000, 0, '분할상사'), (CASH, 0, 4_000_000, '국민은행')], '자재 대금')
            for d in ('2026-11-02', '2026-11-04', '2026-11-06')],
    'F05': [('2026-10-10', 901, [(EXP[0], 15_000_000, 0, '임직원'), (CASH, 0, 15_000_000, '국민은행')], '대표이사 경조금')],
    'G03': [('2026-02-10', 901, [(EXP[0], 2_000_000, 0, '백화점'), (CASH, 0, 2_000_000, '국민은행')], '명절 상품권 구입')],
    'H04': [('2026-04-06', 901, [('[81700]세금과공과', 3_000_000, 0, '세무서'), (CASH, 0, 3_000_000, '국민은행')],
             '부가세 가산세 납부')],
}


def _normal(rng):
    rows = []
    for day in pd.bdate_range('2026-01-02', PERIOD_END):
        no = 0

        def add(lines, memo):
            nonlocal no
            no += 1
            for acct, dr, cr, vendor in lines:
                rows.append((day, no, acct, dr, cr, memo, vendor))

        cust, sup = f'고객{rng.randint(1, 20):02d}', f'공급{rng.randint(1, 15):02d}'
        amt = rng.randrange(1_000_000, 30_000_000, 1000)
        add([(AR, amt + amt // 10, 0, cust), (SALES, 0, amt, cust), (VAT_OUT, 0, amt // 10, cust)], f'{cust} 제품 판매')
        if rng.random() < 0.7:
            add([(CASH, amt, 0, '국민은행'), (AR, 0, amt, cust)], f'{cust} 외상대 입금')
        buy = rng.randrange(1_000_000, 20_000_000, 1000)
        add([(INV, buy, 0, sup), (VAT_IN, buy // 10, 0, sup), (AP, 0, buy + buy // 10, sup)], f'{sup} 원재료 매입')
        if rng.random() < 0.6:
            add([(AP, buy, 0, sup), (CASH, 0, buy, '국민은행')], f'{sup} 외상대 지급')
        e = rng.choice(EXP)
        add([(e, rng.randrange(50_000, 3_000_000, 100), 0, '일반거래처')], '')
        rows[-1] = rows[-1][:5] + ('업무 경비 지출', '일반거래처')
        rows.append((day, no, ACC, 0, rows[-1][3], '업무 경비 지출', '일반거래처'))
        if day.day >= 25 and not any(r[0].month == day.month and r[2] == PAY for r in rows[-200:]):
            add([(PAY, 40_000_000, 0, ''), (WH, 0, 4_000_000, ''), (CASH, 0, 36_000_000, '국민은행')], f'{day.month}월 급여 지급')
        if day == day + pd.offsets.BMonthEnd(0):
            add([(COGS, 150_000_000, 0, ''), (INV, 0, 150_000_000, '')], f'{day.month}월 원가 대체')
    return rows


def make(root: str, company: str = 'synthetic', seed: int = 7) -> dict:
    """합성 분개장을 만들고 {시나리오: [(일자, 번호)]}를 돌려준다."""
    rng = random.Random(seed)
    rows = _normal(rng)
    planted = {}
    for sid, vouchers in PLANTED.items():
        for date, no, lines, memo in vouchers:
            for acct, dr, cr, vendor in lines:
                rows.append((pd.Timestamp(date), no, acct, dr, cr, memo, vendor))
            planted.setdefault(sid, []).append((date, str(no)))
    df = pd.DataFrame(rows, columns=['전표일자', '전표번호', '계정명', '차변', '대변', '적요', '거래처명'])
    df = df.sort_values(['전표일자', '전표번호'], kind='stable')
    df['전표일자'] = df['전표일자'].dt.strftime('%Y-%m-%d')     # 회사 분개장처럼 날짜 문자열로 저장
    out = os.path.join(root, company, 'data', 'current')
    os.makedirs(out, exist_ok=True)
    path = os.path.join(out, '당기_합성_분개장.xlsx')
    df.to_excel(path, index=False)
    return {'path': path, 'planted': planted, 'lines': len(df)}


if __name__ == '__main__':
    root = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                                                             'samples')
    info = make(root)
    print(f'[완료] {info["path"]} — {info["lines"]:,}라인, 심은 시나리오 {len(info["planted"])}개')
    print(f'  실행: python -m jet run --root "{root}" --company synthetic --materiality {MATERIALITY}')
