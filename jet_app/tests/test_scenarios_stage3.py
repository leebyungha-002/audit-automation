# -*- coding: utf-8 -*-
"""3단계 시나리오 단위 테스트 — 시나리오마다 이상 전표를 심어 그 전표만 잡히는지 확인.

전표 표기: V(일자, 번호, [(계정, 차변, 대변[, 거래처]), ...], 적요)
추출 하한 = 중요성 1,000,000,000 × 5% = 50,000,000 (L), 전결 한도 10,000,000
"""
import pandas as pd
import pytest

from conftest import META
from jet import engine
from jet.groups.mapper import account_table, attach_groups
from jet.io.normalize import normalize
from jet.scenarios.base import REGISTRY, Context

L = 50_000_000
CASH, AR, SALES, AP, ACC = '[10300]보통예금', '[10800]외상매출금', '[40100]상품매출', '[25100]외상매입금', '[25300]미지급금'
WELF, INV, MACH = '[81100]복리후생비', '[15000]제품', '[20600]기계장치'


def V(date, no, lines, memo='정상 거래'):
    return [(date, no, ln[0], ln[1], ln[2], memo, ln[3] if len(ln) > 3 else '거래처A') for ln in lines]


def T(date, no, dr, cr, amt, memo='정상 거래', vendor='거래처A'):
    return V(date, no, [(dr, amt, 0, vendor), (cr, 0, amt, vendor)], memo)


def run(sid, *vouchers, extra=None, **params):
    rows = [r for v in vouchers for r in v]
    df = pd.DataFrame(rows, columns=['전표일자', '전표번호', '계정명', '차변', '대변', '적요', '거래처명'])
    df['전표일자'] = pd.to_datetime(df['전표일자'])
    df['전표그룹키'] = df['전표일자'].dt.strftime('%Y%m%d') + '_' + df['전표번호'].astype(str)
    for col, by_no in (extra or {}).items():
        df[col] = df['전표번호'].map(by_no)
    lines, _ = normalize(df, dict(META))
    acc = account_table(lines)
    lines = attach_groups(lines, acc)
    ctx = Context(lines, acc, engine.load_params({'materiality': 1_000_000_000, **params}), '2026-10-31')
    r = engine.run_all(ctx, [sid])[0]
    return r['status'], set(ctx.vouchers.loc[r['hits'].index, 'voucher_no'])


HIT = '추출'


def test_every_scenario_has_a_test():
    import inspect
    import sys
    src = inspect.getsource(sys.modules[__name__]) + open(
        __file__.replace('stage3', 'stage2'), encoding='utf-8').read()
    missing = [s for s in REGISTRY if f"'{s}'" not in src]
    assert not missing, f'테스트 없는 시나리오: {missing}'


# ── 팩 A ──
def test_a02_after_close():
    vs = [T('2026-10-31', 'V1', WELF, CASH, 1000), T('2026-10-31', 'V2', WELF, CASH, 1000)]
    ent = {'V1': '2026-12-05', 'V2': '2026-11-30'}          # 마감 기준일 기본 = 2026-11-30
    assert run('A02', *vs, extra={'작성일': ent}) == (HIT, {'V1'})
    assert run('A02', *vs)[0] == '자료 없음'


def test_a04_unusual_user():
    vs = [T('2026-03-0%d' % i, f'N{i}', WELF, CASH, 1000) for i in range(1, 7)]
    vs += [T('2026-03-10', 'R1', WELF, CASH, 1000), T('2026-03-11', 'R2', WELF, CASH, 1000)]
    users = {**{f'N{i}': 'U1' for i in range(1, 7)}, 'R1': 'U2', 'R2': '대표이사'}
    assert run('A04', *vs, extra={'작성자': users}) == (HIT, {'R1', 'R2'})


def test_a08_rare_combo():
    vs = [T('2026-03-0%d' % i, f'N{i}', WELF, CASH, L) for i in range(1, 7)]
    vs += [T('2026-03-10', 'R1', MACH, AR, L), T('2026-03-11', 'R2', INV, AR, L - 1)]
    assert run('A08', *vs) == (HIT, {'R1'})


def test_a10_holiday():
    vs = [T('2026-10-03', 'V1', WELF, CASH, L),        # 토요일·개천절
          T('2026-10-05', 'V2', WELF, CASH, L),        # 월요일
          T('2026-10-04', 'V3', WELF, CASH, L - 1)]    # 일요일이지만 하한 미만
    assert run('A10', *vs) == (HIT, {'V1'})


def test_a13_just_below_limit():
    vs = [T('2026-03-02', 'V1', WELF, CASH, 9_000_000, vendor='X'), T('2026-03-09', 'V2', WELF, CASH, 9_900_000, vendor='X'),
          T('2026-03-02', 'S1', WELF, CASH, 9_500_000, vendor='Y'),                       # 1회뿐 → 제외
          T('2026-03-02', 'B1', WELF, CASH, 8_999_999, vendor='Z'), T('2026-03-03', 'B2', WELF, CASH, 10_000_000, vendor='Z'),
          T('2026-03-04', 'R1', CASH, AR, 9_500_000, vendor='W'), T('2026-03-05', 'R2', CASH, AR, 9_500_000, vendor='W')]  # 수금
    assert run('A13', *vs) == (HIT, {'V1', 'V2'})


def test_a14_duplicate():
    vs = [T('2026-03-01', 'V1', WELF, ACC, L), T('2026-03-05', 'V2', WELF, ACC, L), T('2026-03-20', 'V3', WELF, ACC, L)]
    assert run('A14', *vs) == (HIT, {'V1', 'V2'})


# ── 팩 B ──
def test_b01_b05_b06_b12_counterparts():
    vs = [T('2026-03-02', 'S1', AR, SALES, 1000), T('2026-03-02', 'S2', WELF, SALES, 1000),
          T('2026-03-03', 'C1', CASH, AR, 1000), T('2026-03-03', 'C2', ACC, AR, 1000),
          T('2026-03-04', 'W1', '[83500]대손상각비', AR, 1000), T('2026-03-04', 'W2', '[11400]단기대여금', AR, 1000),
          T('2026-03-05', 'O1', AP, AR, 1000)]
    assert run('B01', *vs) == (HIT, {'S2'})
    assert run('B05', *vs) == (HIT, {'C2', 'W1', 'W2', 'O1'})
    assert run('B06', *vs) == (HIT, {'W1', 'W2'})
    assert run('B12', *vs) == (HIT, {'C2', 'O1'})       # 미지급금·비용도 채무


def test_b02_b04_sales_timing_and_reversal():
    vs = [T('2026-10-25', 'V1', AR, SALES, L), T('2026-10-01', 'V2', AR, SALES, L),
          T('2026-05-01', 'R1', SALES, AR, L),
          V('2026-05-02', 'R2', [(AR, -L, 0), (SALES, 0, -L)]),          # 음수 매출
          T('2026-05-03', 'R3', SALES, AR, L - 1)]
    assert run('B02', *vs) == (HIT, {'V1'})
    assert run('B04', *vs) == (HIT, {'R1', 'R2'})


def test_b07_allowance():
    vs = [T('2026-10-31', 'V1', '[83500]대손상각비', '[10900]대손충당금', L),
          T('2026-10-31', 'V2', '[83500]대손상각비', '[10900]대손충당금', L - 1)]
    assert run('B07', *vs) == (HIT, {'V1'})


def test_b08_one_time_customer():
    vs = [T('2026-03-02', 'X1', AR, SALES, L, vendor='X'),
          T('2026-03-02', 'Y1', AR, SALES, L, vendor='Y'), T('2026-04-02', 'Y2', AR, SALES, L, vendor='Y')]
    assert run('B08', *vs) == (HIT, {'X1'})


def test_b09_unearned_to_sales():
    vs = [T('2026-03-02', 'V1', '[25900]선수금', SALES, 1000), T('2026-03-02', 'V2', AR, SALES, 1000)]
    assert run('B09', *vs) == (HIT, {'V1'})


def test_b10_monthly_spike():
    vs = [T(f'2026-0{m}-10', f'M{m}', AR, SALES, 10_000_000, vendor='X') for m in range(1, 5)]
    vs.append(T('2026-05-10', 'M5', AR, SALES, 100_000_000, vendor='X'))
    assert run('B10', *vs) == (HIT, {'M5'})


def test_b11_customer_is_supplier():
    vs = [T('2026-03-0%d' % i, f'S{i}', AR, SALES, L * i, vendor='X') for i in range(1, 6)]     # X 매출 5건
    vs += [T('2026-04-02', 'P1', INV, AP, L * 3, vendor='X')]                                 # X 매입(20% 이상)
    vs += [T('2026-03-02', 'Y1', AR, SALES, L * 20, vendor='Y'), T('2026-03-03', 'Y2', INV, AP, L, vendor='Y')]  # 5% → 제외
    assert run('B11', *vs) == (HIT, {'S5', 'S4', 'S3', 'P1'})                                # 매출 상위 3건만


# ── 팩 C ──
def test_c01_c02_c03_expense():
    vs = [T('2026-03-02', 'P1', '[13300]선급비용', WELF, L),
          T('2026-03-03', 'X1', ACC, WELF, L), T('2026-03-03', 'X2', ACC, WELF, L - 1),
          T('2026-03-04', 'D1', ACC, '[93000]잡이익', L), T('2026-03-04', 'D2', ACC, CASH, L)]
    assert run('C01', *vs) == (HIT, {'P1'})
    assert run('C02', *vs) == (HIT, {'P1', 'X1'})
    assert run('C03', *vs) == (HIT, {'X1', 'D1'})


def test_c05_c06_c07_provisions():
    PROV = '[29500]퇴직급여충당부채'
    vs = [T('2026-03-02', 'R1', PROV, '[80200]직원급여', 1000), T('2026-03-03', 'U1', PROV, AR, 1000),
          T('2026-03-04', 'U2', PROV, CASH, 1000), T('2026-10-30', 'E1', '[80200]직원급여', PROV, 1000)]
    assert run('C05', *vs) == (HIT, {'R1'})
    assert run('C06', *vs) == (HIT, {'R1', 'U1'})
    assert run('C07', *vs) == (HIT, {'E1'})


def test_c08_legal_words():
    vs = [T('2026-03-02', 'V1', WELF, CASH, 1000, '소송 합의금'), T('2026-03-02', 'V2', WELF, CASH, 1000)]
    assert run('C08', *vs) == (HIT, {'V1'})


def test_c09_monthly_drop():
    vs = [T(f'2026-0{m}-10', f'M{m}', WELF, CASH, 100_000_000) for m in range(1, 6)]
    vs.append(T('2026-06-10', 'M6', WELF, CASH, 1_000_000))
    assert run('C09', *vs) == (HIT, {'M6'})


# ── 팩 D ──
def test_d04_d06_d07_fixed_assets():
    DEP = '[20700]감가상각누계액'
    vs = [T('2026-03-02', 'A1', '[81800]감가상각비', DEP, 1000), T('2026-03-02', 'A2', CASH, DEP, 1000),
          T('2026-03-03', 'S1', CASH, MACH, 1000), T('2026-10-25', 'B1', MACH, ACC, L), T('2026-10-25', 'B2', MACH, ACC, L - 1)]
    assert run('D04', *vs) == (HIT, {'A2'})
    assert run('D06', *vs) == (HIT, {'S1'})
    assert run('D07', *vs) == (HIT, {'B1'})


def test_d08_d09_inventory():
    COGS = '[45100]상품매출원가'
    vs = [T('2026-03-02', 'I1', INV, '[93000]잡이익', 1000), T('2026-03-02', 'I2', INV, AP, 1000),
          T('2026-03-03', 'I3', WELF, INV, 1000), T('2026-03-04', 'I4', INV, COGS, L),
          T('2026-03-05', 'W1', COGS, INV, 1000, '재고 폐기'), T('2026-03-05', 'W2', COGS, INV, 1000)]
    assert run('D08', *vs) == (HIT, {'I1', 'I3', 'I4'})
    assert run('D09', *vs) == (HIT, {'W1'})


def test_d10_d11():
    vs = [T('2026-03-02', 'R1', '[23200]특허권', '[82600]경상연구개발비', 1000),
          T('2026-03-03', 'N1', '[17800]매도가능증권', CASH, L), T('2026-03-03', 'N2', '[17800]매도가능증권', CASH, L - 1)]
    assert run('D10', *vs) == (HIT, {'R1'})
    assert run('D11', *vs) == (HIT, {'N1'})


# ── 팩 E ──
def test_e01_e03_e04_e05_borrowing():
    ST, LT = '[26000]단기차입금', '[29300]장기차입금'
    vs = [T('2026-03-02', 'B1', ACC, ST, 1000), T('2026-03-02', 'B2', CASH, ST, 1000),
          T('2026-03-03', 'I1', CASH, '[93100]이자비용', 1000),
          T('2026-10-25', 'L1', LT, ST, 1000), T('2026-10-25', 'L2', ST, ST, 1000),
          T('2026-03-04', 'F1', '[93800]매출채권처분손실', AR, 1000)]
    assert run('E01', *vs) == (HIT, {'B1'})              # 차입금 간 대체는 제외
    assert run('E03', *vs) == (HIT, {'I1'})
    assert run('E04', *vs) == (HIT, {'L1'})
    assert run('E05', *vs) == (HIT, {'F1'})


def test_e07_e08_e11_cash():
    vs = [T('2026-10-31', 'T1', CASH, '[10200]당좌예금', 1000), T('2026-03-02', 'G1', '[13400]가지급금', CASH, 1000),
          T('2026-10-04', 'H1', WELF, CASH, L), T('2026-10-05', 'H2', WELF, CASH, L)]
    assert run('E07', *vs) == (HIT, {'T1'})
    assert run('E08', *vs) == (HIT, {'G1'})
    assert run('E11', *vs) == (HIT, {'H1'})


def test_e09_split_payment():
    def pay(d, no, amt, payee):
        return V(d, no, [(ACC, amt, 0, payee), (CASH, 0, amt, '기업은행')])
    vs = [pay('2026-03-02', 'X1', 4_000_000, 'X'), pay('2026-03-04', 'X2', 4_000_000, 'X'),
          pay('2026-03-06', 'X3', 4_000_000, 'X'), pay('2026-03-02', 'Y1', 4_000_000, 'Y'),
          pay('2026-04-01', 'Z1', 6_000_000, 'Z'), pay('2026-04-20', 'Z2', 6_000_000, 'Z')]
    assert run('E09', *vs) == (HIT, {'X1', 'X2', 'X3'})


def test_e10_cash_on_hand():
    vs = [T('2026-03-02', 'C1', '[10100]현금', CASH, L), T('2026-03-02', 'C2', '[10100]현금', CASH, L - 1)]
    assert run('E10', *vs) == (HIT, {'C1'})
    assert run('E10', T('2026-03-02', 'C3', WELF, CASH, L))[0] == '해당계정 없음'


# ── 팩 F ──
def test_f02_f03_f06_loans():
    LOAN = '[11400]단기대여금'
    vs = [T('2026-03-02', 'L1', LOAN, CASH, 1000), T('2026-03-03', 'R1', '[12000]미수금', LOAN, 1000),
          T('2026-03-04', 'R2', CASH, LOAN, 1000), T('2026-03-05', 'S1', CASH, '[25700]가수금', 1000)]
    assert run('F02', *vs) == (HIT, {'L1'})
    assert run('F03', *vs) == (HIT, {'R1'})
    assert run('F06', *vs) == (HIT, {'S1'})


def test_f04_repay_and_relend():
    LOAN = '[11400]단기대여금'
    vs = [T('2026-03-01', 'X1', CASH, LOAN, 1000, vendor='X'), T('2026-03-15', 'X2', LOAN, CASH, 1000, vendor='X'),
          T('2026-01-01', 'Y1', LOAN, CASH, 1000, vendor='Y'), T('2026-05-01', 'Y2', CASH, LOAN, 1000, vendor='Y')]
    assert run('F04', *vs) == (HIT, {'X1', 'X2'})


# ── 팩 G ──
def test_g01_payroll_spike():
    PAY = '[80200]직원급여'
    vs = [T(f'2026-0{m}-25', f'M{m}', PAY, CASH, 10_000_000) for m in range(1, 5)]
    vs.append(T('2026-05-25', 'M5', PAY, CASH, 50_000_000))
    assert run('G01', *vs) == (HIT, {'M5'})


def test_g02_entertainment():
    ENT = '[81300]접대비'
    vs = [T('2026-03-02', 'B1', ENT, ACC, 10_000_000, vendor='A'),
          T('2026-04-01', 'S1', ENT, ACC, 4_000_000, vendor='X'), T('2026-04-03', 'S2', ENT, ACC, 4_000_000, vendor='X'),
          T('2026-04-05', 'S3', ENT, ACC, 4_000_000, vendor='X'), T('2026-06-01', 'N1', ENT, ACC, 4_000_000, vendor='Y')]
    assert run('G02', *vs) == (HIT, {'B1', 'S1', 'S2', 'S3'})


def test_g03_cash_like_goods():
    vs = [T('2026-03-02', 'V1', WELF, ACC, 1000, '명절 상품권 구입'), T('2026-03-02', 'V2', CASH, AR, 1000, '상품권 회수')]
    assert run('G03', *vs) == (HIT, {'V1'})


# ── 팩 H ──
def test_h01_nonoperating():
    vs = [T('2026-03-02', 'V1', CASH, '[90100]이자수익', L), T('2026-03-02', 'V2', CASH, '[90100]이자수익', L - 1)]
    assert run('H01', *vs) == (HIT, {'V1'})


def test_h02_misc_offset():
    vs = [T('2026-03-02', 'V1', '[98000]잡손실', AR, 1_000_000), T('2026-03-02', 'V2', '[98000]잡손실', CASH, 1_000_000),
          T('2026-03-03', 'V4', '[98000]잡손실', AR, 999_999)]                                   # 소액 정리 제외
    assert run('H02', *vs) == (HIT, {'V1'})
    assert run('H02', T('2026-03-02', 'V3', WELF, CASH, 1000))[0] == '해당계정 없음'


def test_h03_h04_keywords():
    vs = [T('2026-03-02', 'S1', CASH, '[90500]잡이익', 1000, '정부 보조금 입금'),
          T('2026-03-02', 'P1', '[81700]세금과공과', CASH, 1000, '부가세 가산세 납부'),
          T('2026-03-02', 'N1', WELF, CASH, 1000)]
    assert run('H03', *vs) == (HIT, {'S1'})
    assert run('H04', *vs) == (HIT, {'P1'})


def test_h05_income_tax():
    TAX = '[99800]법인세비용'
    vs = [T('2026-03-02', 'V1', TAX, '[93000]잡이익', 1000), T('2026-03-02', 'V2', TAX, '[26100]미지급법인세', 1000)]
    assert run('H05', *vs) == (HIT, {'V1'})


def test_h06_vat_to_pl():
    VI, VO = '[13500]부가세대급금', '[25500]부가세예수금'
    vs = [V('2026-03-02', 'C1', [(VO, L, 0), (VI, 0, L - 100), ('[93000]잡이익', 0, 100)]),   # 정리 전표 + 잡이익
          T('2026-03-03', 'N1', WELF, VI, L),                                                  # 불공제
          V('2026-03-04', 'P1', [(WELF, L, 0), (VI, L // 10, 0), (ACC, 0, L + L // 10)])]      # 정상 매입
    assert run('H06', *vs) == (HIT, {'C1', 'N1'})
