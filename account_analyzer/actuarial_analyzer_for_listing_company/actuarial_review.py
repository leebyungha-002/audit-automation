"""K-IFRS 1019 확정급여채무(예측단위적립방식) 계리보고서 검증앱 — 상장사용 엔진.

일반기업회계기준 퇴직금 추계액 앱(severance_analyzer)과 달리, 상장사 DBO는 계리법인이 예측단위적립방식
(PUC)으로 산정하므로 앱이 DBO를 처음부터 재계산하지 않는다(계리사 감소율표·승급률표를 복제하지 못하면
근사치 차이가 진짜 오류인지 모델 단순화 때문인지 구분이 안 됨 — 2026-08-17 설계 논의 결론).
대신 감사인이 계리사의 작업을 이용할 때 필요한 절차를 자동화한다:
  (1) 보고서 내부 산술·연결 검증 — 롤포워드(기초+변동=기말), 표 간 일치(재무상태표↔변동표↔손익·OCI),
      민감도표·만기표·인원현황 내부 정합성
  (2) 가정 합리성 분석적 절차 — 이자비용·이자수익 재계산(전기말 할인율 × 기간, 지급액 기중 발생 가정),
      재무적가정 변동 보험수리적손익을 '보고서 민감도'의 2차 보간으로 재추정, 할인율 vs 수익률곡선,
      경험조정 규모
  (3) 회사계상·외부증빙 대사 — 재무제표 계상액, 운용사 잔고·지급액, 분개장 지급액, 재직자 명부

입력: input_data/actuarial_<회사>_information_fy<연도>.xlsx
대체어: input_data/actuarial_<회사>_names.xlsx (비식별 PDF의 바뀐 이름 → 실제 이름, 첫 실행 시 자동 생성)
  - '기준정보' 시트: 계리보고서 PDF 파일명, 회사계상 금액 등(빈칸이면 해당 대사 생략)
  - '보고서값' 시트: PDF에서 자동 추출한 보고서 수치. 최초 실행 시 PDF를 읽어 채우고, 이후에는 이 시트를
    그대로 사용한다 — 다른 계리법인 보고서라 추출이 틀린 칸은 감사인이 직접 고쳐 쓰면 된다(--reparse 로 재추출).
출력: output/actuarial_review_<회사>_<기준일>.xlsx

실행 예:
    python actuarial_review.py --pdf "26.2Q 퇴직급여계리평가보고서_비식별.pdf" --company sample
    python actuarial_review.py --file actuarial_sample_information_fy2026.xlsx
    python actuarial_review.py --template            (빈 입력 템플릿 생성)
"""
import argparse
import calendar
import glob
import os
import re
import sys
from datetime import date, datetime

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
INPUT_DIR = os.path.join(HERE, "input_data")
OUTPUT_DIR = os.path.join(HERE, "output")
sys.path.insert(0, HERE)

TIE_TOL = 2              # 산술 일치 허용차(원) — 보고서 원단위 반올림
RATIO_TOL = 0.0001       # 비율(%) 일치 허용차 — 보고서가 소수 둘째자리(%)까지 표시
DEFAULT_INTEREST_TOL = 0.05
DEFAULT_REMEAS_TOL = 0.10
DEFAULT_EXP_ADJ_TOL = 0.05

PLANS = [("pb", "퇴직급여"), ("olb", "기타장기종업원급여")]
TABLES = ["BS", "PA", "DBO", "PL", "OCI", "ASSUMP"]
TABLE_NAMES = {
    "BS": "순확정급여부채", "PA": "사외적립자산변동", "DBO": "확정급여채무변동",
    "PL": "당기손익", "OCI": "기타포괄손익", "ASSUMP": "보험수리적가정",
}
TABLE_BY_NAME = {v: k for k, v in TABLE_NAMES.items()}
SENS_NAMES = {"disc": "민감도_할인율", "wage": "민감도_임금상승률"}
SENS_BY_NAME = {v: k for k, v in SENS_NAMES.items()}

# 기준정보 시트 항목 (라벨, 설명) — 라벨로 값을 찾으므로 행 순서가 바뀌어도 된다.
INFO_ITEMS = [
    ("회사명", "산출물 파일명에 쓰임"),
    ("계리보고서 PDF 파일명", "input_data 폴더 안의 PDF 파일명"),
    ("결산월", "기본 12. 기초일(직전 결산일) 계산에 사용"),
    ("전전기말 할인율(퇴직급여)", "선택 — 입력 시 전기(비교기간) 이자비용 합리성도 검토. 예: 4.5%"),
    ("전전기말 할인율(기타장기종업원급여)", "선택"),
    ("이자 합리성 허용오차", f"기본 {DEFAULT_INTEREST_TOL:.0%}"),
    ("재측정 합리성 허용오차", f"기본 {DEFAULT_REMEAS_TOL:.0%}"),
    ("경험조정 유의기준(기초DBO 대비)", f"기본 {DEFAULT_EXP_ADJ_TOL:.0%}"),
    ("회사계상 확정급여채무(퇴직급여)", "당기말 재무제표 계상액(양수)"),
    ("회사계상 사외적립자산", "당기말 재무제표 계상액(양수)"),
    ("회사계상 순확정급여부채", "당기말 재무제표 계상액(자산이면 음수)"),
    ("회사계상 당기손익 확정급여원가", "당기 퇴직급여(비용) 계상액"),
    ("회사계상 재측정요소(OCI, 세전)", "보고서와 같은 부호: 손실 +, 이익 −"),
    ("회사계상 기타장기종업원급여부채", "당기말 재무제표 계상액"),
    ("회사계상 기타장기종업원급여 비용", "당기 비용 계상액"),
    ("전기 감사받은 확정급여채무", "전기 감사보고서 금액 — 보고서 전기말 금액과 대사"),
    ("전기 감사받은 사외적립자산", "전기 감사보고서 금액(양수)"),
    ("사외적립자산 기말잔액(운용사 잔고증명)", "운용사 확인서 금액(양수)"),
    ("사외적립자산 지급액(운용사 확인)", "당기 퇴직연금 지급액(양수)"),
    ("기여금 납부액(분개장)", "당기 사외적립자산 납입액(양수)"),
    ("퇴직금 회사 직접지급액(분개장)", "당기 회사 직접 지급 퇴직금(양수)"),
    ("회사 제출 재직자 수", "기준일 현재 재직자 명부 인원"),
    ("회사 제출 평균임금 합계", "재직자 명부의 평균임금 합계 — 보고서 '평균임금 합'과 대사"),
    ("당기 실제 퇴직자 수(일반직)", "선택 — 기초일~기준일 실제 퇴직자(중간정산 제외). 가정 퇴직률 기대 퇴직자 수와 비교"),
]

# 기준정보 '값' 칸 메모 — 수기 입력 항목의 출처·입력요령(PDF에서 자동으로 채워지지 않음)
_SRC_FS = "【출처】 회사 재무제표·시산표(당기말)\n"
_MEMO_TAIL = "\n\n※ PDF에서 자동으로 채워지지 않는 수기 입력 칸입니다. 비우면 해당 대사는 '자료없음'으로 표시됩니다."
INFO_MEMOS = {
    "회사명": "【선택】 결과 파일명·제목에 쓰입니다.\n비우면 입력파일명의 회사 키(예: kyungnam)를 씁니다.\n※ 실제 회사명을 결과에만 보이게 하려면 여기 대신 actuarial_<회사>_names.xlsx(대체어 파일)에 적으세요.",
    "계리보고서 PDF 파일명": "【필수】 input_data 폴더에 넣은 계리보고서 PDF 파일명.\n확장자(.pdf)는 생략해도 됩니다.\n'보고서값' 시트가 비어 있으면 이 PDF를 읽어 자동으로 채웁니다(다시 읽으려면 보고서값 시트를 비우거나 --reparse).",
    "결산월": "【선택】 회사 결산월 숫자(예: 12, 3). 비우면 12.\n기초일(직전 결산일)·당기 경과기간 계산에 씁니다.",
    "전전기말 할인율(퇴직급여)": "【선택】 【출처】 전기 계리보고서(전전기말 기준 할인율)\n예: 4.5% 또는 0.045\n입력하면 비교기간(전기) 이자비용 재계산 검토가 추가됩니다. 이번 보고서에는 이 값이 없습니다.",
    "전전기말 할인율(기타장기종업원급여)": "【선택】 【출처】 전기 계리보고서 — 기타장기종업원급여(장기근속포상 등) 할인율.\n입력하면 비교기간 이자비용 검토가 추가됩니다.",
    "이자 합리성 허용오차": "【선택】 이자비용·이자수익 재계산 허용 차이율. 비우면 5%.",
    "재측정 합리성 허용오차": "【선택】 재무적가정 보험수리적손익 재추정 허용 차이율. 비우면 10%.",
    "경험조정 유의기준(기초DBO 대비)": "【선택】 경험조정 손익이 기초 DBO의 몇 %를 넘으면 '추가검토'로 볼지. 비우면 5%.",
    "회사계상 확정급여채무(퇴직급여)": _SRC_FS + "계정: 확정급여채무(퇴직급여충당부채) 당기말 잔액\n부호: 양수로 입력",
    "회사계상 사외적립자산": _SRC_FS + "계정: 사외적립자산(퇴직연금운용자산) 당기말 잔액\n부호: 양수로 입력(재무제표에 차감 표시돼도 양수)",
    "회사계상 순확정급여부채": _SRC_FS + "= 확정급여채무 − 사외적립자산\n부호: 부채면 양수, 순확정급여자산이면 음수",
    "회사계상 당기손익 확정급여원가": _SRC_FS + "계정: 퇴직급여(비용) 중 확정급여제도분 — 당기 누적 계상액\n(근무원가+순이자 등. 확정기여형 퇴직급여는 제외)",
    "회사계상 재측정요소(OCI, 세전)": _SRC_FS + "계정: 확정급여제도의 재측정요소(기타포괄손익) 당기 발생액, 법인세 효과 차감 전\n부호: 보고서와 같게 — 손실 +, 이익 −",
    "회사계상 기타장기종업원급여부채": _SRC_FS + "계정: 기타장기종업원급여부채(장기근속포상 등) 당기말 잔액\n해당 제도가 없으면 비워 두세요.",
    "회사계상 기타장기종업원급여 비용": _SRC_FS + "기타장기종업원급여 당기 비용 계상액(재측정 포함 전액 당기손익)\n해당 제도가 없으면 비워 두세요.",
    "전기 감사받은 확정급여채무": "【출처】 전기 감사보고서(재무제표 주석) — 전기말 확정급여채무\n보고서의 전기말(기초) 금액과 맞는지 확인합니다. 부호: 양수",
    "전기 감사받은 사외적립자산": "【출처】 전기 감사보고서(재무제표 주석) — 전기말 사외적립자산\n부호: 양수",
    "사외적립자산 기말잔액(운용사 잔고증명)": "【출처】 퇴직연금 운용사(은행·보험사·증권사) 잔고증명서/조회서 — 기준일 잔액\n운용사가 여러 곳이면 합계. 부호: 양수",
    "사외적립자산 지급액(운용사 확인)": "【출처】 운용사 퇴직연금 지급내역 확인서 — 기초일~기준일 퇴직연금에서 지급된 금액 합계\n부호: 양수",
    "기여금 납부액(분개장)": "【출처】 분개장/계정별원장 — 사외적립자산(퇴직연금운용자산) 차변 중 회사가 납입한 부담금 합계(기초일~기준일)\n운용수익·이자 입금은 제외. 부호: 양수",
    "퇴직금 회사 직접지급액(분개장)": "【출처】 분개장/계정별원장 — 퇴직급여충당부채 차변 중 퇴직연금이 아닌 회사 현금으로 직접 지급한 퇴직금(기초일~기준일)\n부호: 양수",
    "회사 제출 재직자 수": "【출처】 회사가 계리법인에 제출한 기준일 재직자 명부의 인원 수\n보고서 인원현황 합계와 대사합니다.",
    "회사 제출 평균임금 합계": "【출처】 같은 재직자 명부의 평균임금(월) 합계\n보고서 '평균임금 합'과 대사합니다.",
    "당기 실제 퇴직자 수(일반직)": "【선택】 【출처】 인사자료·퇴직자 명부 — 기초일~기준일 실제 퇴직한 일반직 인원\n중간정산·임원·계약직 제외. 가정 퇴직률로 계산한 기대 퇴직자 수와 비교합니다.",
}


def _apply_info_memos(ws):
    from openpyxl.comments import Comment
    for r in range(2, ws.max_row + 1):
        lab = ws.cell(row=r, column=1).value
        memo = INFO_MEMOS.get(lab)
        if memo:
            if "【출처】" in memo:
                memo += _MEMO_TAIL
            cm = Comment(memo, "audit-automation")
            cm.width, cm.height = 360, 170
            ws.cell(row=r, column=2).comment = cm


HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(bold=True, color="FFFFFF")
SUB_FILL = PatternFill("solid", fgColor="DDEBF7")
BAD_FILL = PatternFill("solid", fgColor="F8CBAD")
WARN_FILL = PatternFill("solid", fgColor="FFF2CC")
OK_FILL = PatternFill("solid", fgColor="E2EFDA")
REQ_FILL = PatternFill("solid", fgColor="C00000")   # 필수 열 머리

# 기초자료(RAW_DATA) 시트 — 회사가 계리법인에 보낸 명부. (열이름, 필수여부, 설명, 형식)
# 열 순서가 달라도 열이름으로 찾는다. 형식: date/num/amt/text
_EMP_COLS = [
    ("사번", True, "명부 간 연결 키(전기·당기·퇴직자 명부에 같은 사번)", "text"),
    ("성명", False, "선택 — 표본 대조용", "text"),
    ("생년월일", True, "연령 계산(평균연령·연령대별 퇴직률)", "date"),
    ("성별", True, "남 / 여", "text"),
    ("입사일", True, "그룹 입사일", "date"),
    ("퇴직금기산일", False, "중간정산·임원승진 등으로 기산일이 입사일과 다르면 입력(빈칸=입사일)", "date"),
    ("중간정산일", False, "중간정산 받은 경우 최종 정산일", "date"),
    ("직군", True, "보고서 인원현황 구분과 같게: 일반직 / 임원 / 계약직", "text"),
    ("평균임금", True, "기준일 직전 3개월 월평균임금(원) — 보고서 '평균임금 합'과 대사", "amt"),
    ("임원지급배수", False, "임원 퇴직금 지급배수(임원만, 빈칸=1)", "num"),
    ("퇴직금추계액", False, "선택 — 회사 계산 기준일 퇴직금 추계액(없으면 앱이 평균임금×근속연수로 계산)", "amt"),
    ("비고", False, "", "text"),
]
CENSUS_SHEETS = {
    "당기재직자": ("기준일(당기말) 현재 재직자 명부 — 계리법인에 보낸 파일 그대로", _EMP_COLS),
    "전기재직자": ("전기말 재직자 명부 — 전기 계리평가에 쓴 파일", _EMP_COLS),
    "당기퇴직자": ("기초일 다음날~기준일 퇴직자·중간정산자 명부", [
        ("사번", True, "재직자 명부와 같은 사번", "text"),
        ("성명", False, "선택", "text"),
        ("생년월일", False, "빈칸이면 전기재직자 명부에서 사번으로 가져옴", "date"),
        ("성별", False, "빈칸이면 전기재직자 명부에서 가져옴", "text"),
        ("입사일", False, "빈칸이면 전기재직자 명부에서 가져옴", "date"),
        ("퇴사일", True, "중간정산은 정산일", "date"),
        ("퇴사구분", True, "퇴직 / 중간정산 / 전출 / 임원승진", "text"),
        ("직군", True, "일반직 / 임원 / 계약직", "text"),
        ("사외적립자산 지급액", True, "퇴직연금(DB) 운용사가 지급한 금액(원) — 보고서 사외적립자산 급여지급액과 대사", "amt"),
        ("회사 직접 지급액", True, "회사가 직접 지급한 금액(원) — 보고서 확정급여채무 급여지급액 중 회사 부담분", "amt"),
        ("지급일", False, "선택", "date"),
        ("비고", False, "", "text"),
    ]),
}
CENSUS_LISTS = {"성별": '"남,여"', "직군": '"일반직,임원,계약직"', "퇴사구분": '"퇴직,중간정산,전출,임원승진"'}
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
AMT_FMT = '#,##0;(#,##0);"-"'
PCT_FMT = "0.000%"


# ════════════════════════════════════════════════════════════════
# 입력파일(기준정보 / 보고서값) 입출력
# ════════════════════════════════════════════════════════════════
def flatten(data):
    """parse_report() 결과 → '보고서값' 시트 행 [(구분, 표, 키, 항목, 값1..값4)]"""
    rows = []
    for k, v in data["meta"].items():
        rows.append(("공통", "메타", k, k, v, None, None, None))
    for pk, pname in PLANS:
        P = data[pk]
        for tb in TABLES:
            if not P[tb]:
                continue
            cols = P["cols"].get(tb, [])
            rows.append((pname, TABLE_NAMES[tb], "_열머리", "열머리", *(cols + [None, None])[:2], None, None))
            for key, vals in P[tb].items():
                rows.append((pname, TABLE_NAMES[tb], key, P["labels"].get(tb, {}).get(key, key),
                             vals[0], vals[1], None, None))
        for sub, S in P["SENS"].items():
            nm = SENS_NAMES.get(sub, "민감도_" + sub)
            rows.append((pname, nm, "shift", "변동폭", S.get("shift"), None, None, None))
            for key, lab in (("dbo", "확정급여채무"), ("chg", "확정급여채무의 변화량"), ("ratio", "기말채무 대비 비율")):
                if S.get(key):
                    rows.append((pname, nm, key, lab + " (상승/기준/하락)", *S[key], None))
        M = P["MAT"]
        for lab, val in M["items"]:
            rows.append((pname, "만기", "item", lab, val, None, None, None))
        if M["total"] is not None:
            rows.append((pname, "만기", "total", "합계", M["total"], None, None, None))
        if M["wam"] is not None:
            rows.append((pname, "만기", "wam", "가중평균만기(년)", M["wam"], None, None, None))
    for cat, vals in data["census"].items():
        rows.append(("공통", "인원현황", cat, cat + " (인원/평균연령/평균근속/평균임금합)", *(list(vals) + [None] * 4)[:4]))
    D = data["disc_detail"]
    for key, lab in (("pb", "할인율(퇴직급여)"), ("olb", "할인율(기타장기종업원급여)"),
                     ("rating", "채권 신용등급"), ("expected_service", "기대잔존근무년수")):
        if D.get(key) is not None:
            rows.append(("공통", "할인율세부", key, lab, D[key], None, None, None))
    if data.get("wage_total") is not None:
        rows.append(("공통", "할인율세부", "wage_total", "임금상승률(Base-up & 승급률)", data["wage_total"], None, None, None))
    for key in ("spot", "ytm"):
        for lab, yrs, rate in D.get(key, []):
            rows.append(("공통", "할인율곡선", key, lab, yrs, rate, None, None))
    for name, txt in (data.get("rate_basis") or {}).items():
        rows.append(("공통", "기초율근거", name, name, txt, None, None, None))
    for name, tbl in (data.get("age_rates") or {}).items():
        for age, rate in tbl.items():
            rows.append(("공통", "예시연령기초율", name, age, rate, None, None, None))
    return rows


def unflatten(rows):
    from report_parser import _empty_plan
    data = {"meta": {}, "pb": _empty_plan(), "olb": _empty_plan(), "census": {},
            "disc_detail": {"spot": [], "ytm": []}, "wage_total": None,
            "rate_basis": {}, "age_rates": {}}
    pmap = {n: k for k, n in PLANS}
    for gb, tb, key, lab, v1, v2, v3, v4 in rows:
        if not tb or not key:
            continue
        if gb == "공통":
            if tb == "메타":
                data["meta"][key] = v1
            elif tb == "인원현황":
                data["census"][key] = [v1, v2, v3, v4]
            elif tb == "할인율세부":
                if key == "wage_total":
                    data["wage_total"] = v1
                else:
                    data["disc_detail"][key] = v1
            elif tb == "할인율곡선":
                data["disc_detail"].setdefault(key, []).append((lab, v1, v2))
            elif tb == "기초율근거":
                data["rate_basis"][key] = v1
            elif tb == "예시연령기초율":
                try:
                    data["age_rates"].setdefault(key, {})[int(_num(lab))] = _num(v1)
                except (TypeError, ValueError):
                    pass
            continue
        pk = pmap.get(gb)
        if not pk:
            continue
        P = data[pk]
        if tb in TABLE_BY_NAME:
            t = TABLE_BY_NAME[tb]
            if key == "_열머리":
                P["cols"][t] = [c for c in (v1, v2) if c]
            else:
                P[t][key] = [v1, v2]
                P["labels"].setdefault(t, {})[key] = lab
        elif tb.startswith("민감도_"):
            sub = SENS_BY_NAME.get(tb, tb[4:])
            S = P["SENS"].setdefault(sub, {})
            S[key] = v1 if key == "shift" else [v1, v2, v3]
        elif tb == "만기":
            if key == "item":
                P["MAT"]["items"].append((lab, v1))
            else:
                P["MAT"][key] = v1
    return data


def _style_header(ws, row, ncol):
    for c in range(1, ncol + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill, cell.font, cell.border = HDR_FILL, HDR_FONT, BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def write_info_file(path, info_values=None, report_rows=None):
    """입력파일 생성/갱신. 기존 파일이 있으면 기준정보는 보존하고 보고서값 시트만 교체한다."""
    if os.path.exists(path):
        wb = openpyxl.load_workbook(path)
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "기준정보"
        ws.append(["항목", "값", "설명"])
        _style_header(ws, 1, 3)
        for lab, desc in INFO_ITEMS:
            ws.append([lab, (info_values or {}).get(lab), desc])
        for r in range(2, ws.max_row + 1):
            for c in range(1, 4):
                ws.cell(row=r, column=c).border = BORDER
            ws.cell(row=r, column=2).fill = WARN_FILL
        ws.column_dimensions["A"].width = 38
        ws.column_dimensions["B"].width = 42
        ws.column_dimensions["C"].width = 70
        _write_guide(wb)
    if "기준정보" in wb.sheetnames:   # 앱 업데이트로 늘어난 기준정보 항목을 기존 파일에도 추가
        ws = wb["기준정보"]
        have = {ws.cell(row=r, column=1).value for r in range(2, ws.max_row + 1)}
        for lab, desc in INFO_ITEMS:
            if lab not in have:
                ws.append([lab, None, desc])
                for c in range(1, 4):
                    ws.cell(row=ws.max_row, column=c).border = BORDER
                ws.cell(row=ws.max_row, column=2).fill = WARN_FILL
    if "기준정보" in wb.sheetnames:
        _apply_info_memos(wb["기준정보"])
    if "기준정보" in wb.sheetnames and info_values:
        ws = wb["기준정보"]
        for r in range(2, ws.max_row + 1):
            lab = ws.cell(row=r, column=1).value
            if lab in info_values and ws.cell(row=r, column=2).value in (None, ""):
                ws.cell(row=r, column=2).value = info_values[lab]
    if report_rows is not None:
        if "보고서값" in wb.sheetnames:
            del wb["보고서값"]
        ws = wb.create_sheet("보고서값", 1)
        ws.append(["구분", "표", "키", "항목(보고서 원문)", "값1(당기/상승)", "값2(전기/기준)", "값3(하락)", "값4"])
        _style_header(ws, 1, 8)
        for r in report_rows:
            ws.append(list(r))
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.border = BORDER
                if isinstance(cell.value, float) and abs(cell.value) < 1 and cell.column >= 5:
                    cell.number_format = "0.000%" if row[1].value not in ("인원현황", "만기") else "0.00"
                elif isinstance(cell.value, (int, float)) and cell.column >= 5:
                    cell.number_format = "#,##0.##"
        for col, w in zip("ABCDEFGH", (18, 18, 14, 48, 18, 18, 18, 16)):
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "A2"
    _add_census_sheets(wb)
    wb.save(path)


def _add_census_sheets(wb):
    """기초자료 명부 시트(당기재직자·전기재직자·당기퇴직자)가 없으면 빈 양식으로 추가한다(기존 시트는 보존).
    1행=열이름(필수 빨강), 2행=작성설명, 3행부터 데이터."""
    from openpyxl.comments import Comment
    from openpyxl.worksheet.datavalidation import DataValidation
    for name, (title, cols) in CENSUS_SHEETS.items():
        if name in wb.sheetnames:
            continue
        ws = wb.create_sheet(name)
        for i, (col, req, desc, fmt) in enumerate(cols, 1):
            h = ws.cell(row=1, column=i, value=col)
            h.fill, h.font, h.border = (REQ_FILL if req else HDR_FILL), HDR_FONT, BORDER
            h.alignment = Alignment(horizontal="center", vertical="center")
            h.comment = Comment(("[필수] " if req else "[선택] ") + desc, "audit")
            d = ws.cell(row=2, column=i, value=("[필수] " if req else "") + desc)
            d.fill, d.border = SUB_FILL, BORDER
            d.font = Font(italic=True, size=9, color="595959")
            d.alignment = Alignment(wrap_text=True, vertical="top")
            letter = get_column_letter(i)
            ws.column_dimensions[letter].width = {"date": 13, "amt": 16, "num": 11}.get(fmt, 14)
            for r in range(3, 2003):
                if fmt == "date":
                    ws.cell(row=r, column=i).number_format = "yyyy-mm-dd"
                elif fmt == "amt":
                    ws.cell(row=r, column=i).number_format = "#,##0"
            if col in CENSUS_LISTS:
                dv = DataValidation(type="list", formula1=CENSUS_LISTS[col], allow_blank=True)
                dv.add(f"{letter}3:{letter}5000")
                ws.add_data_validation(dv)
        ws.row_dimensions[2].height = 60
        ws.freeze_panes = "B3"
        ws.sheet_properties.tabColor = "70AD47"
        ws.cell(row=1, column=len(cols) + 2, value=title).font = Font(bold=True, color="1F4E78")


def read_census(path):
    """명부 시트 → {시트명: [ {열이름: 값} ... ]}. 열이름으로 찾고, 2행(작성설명)·빈 행은 건너뛴다.
    시트가 없거나 비어 있으면 해당 키 없음."""
    wb = openpyxl.load_workbook(path, data_only=True)
    out = {}
    for name, (_, cols) in CENSUS_SHEETS.items():
        if name not in wb.sheetnames:
            continue
        ws = wb[name]
        head = [str(c.value).strip() if c.value is not None else "" for c in ws[1]]
        idx = {col: head.index(col) for col, *_ in cols if col in head}
        recs = []
        for row in ws.iter_rows(min_row=3, values_only=True):
            if not row or all(v in (None, "") for v in row):
                continue
            rec = {}
            for col, _, _, fmt in cols:
                v = row[idx[col]] if col in idx and idx[col] < len(row) else None
                if fmt == "date" and isinstance(v, datetime):
                    v = v.date()
                elif fmt in ("amt", "num"):
                    v = _num(v) if v not in (None, "") else None
                elif isinstance(v, str):
                    v = v.strip() or None
                rec[col] = v
            if rec.get("사번") is not None:
                rec["사번"] = str(rec["사번"]).strip()
                recs.append(rec)
        if recs:
            out[name] = recs
    return out


def _write_guide(wb):
    ws = wb.create_sheet("작성안내")
    lines = [
        "K-IFRS 1019 계리보고서 검증앱 — 입력파일 작성안내",
        "",
        "1. 계리보고서 PDF를 input_data 폴더에 넣고 '기준정보'의 '계리보고서 PDF 파일명'에 파일명을 적습니다.",
        "   (런처에서 PDF를 직접 고르면 이 파일이 자동 생성됩니다.)",
        "2. 첫 실행 때 PDF에서 수치를 읽어 '보고서값' 시트를 채웁니다. 이후 실행은 '보고서값' 시트를 그대로 씁니다.",
        "   → 다른 계리법인 보고서라 일부 칸이 잘못 읽혔다면 '보고서값'을 직접 고친 뒤 다시 실행하세요.",
        "   → PDF를 바꿨으면 --reparse 옵션(또는 '보고서값' 시트 삭제)으로 다시 읽습니다.",
        "3. '기준정보'의 회사계상·외부증빙 금액은 선택입니다. 빈칸이면 해당 대사는 '자료없음'으로 표시됩니다.",
        "",
        "보고서값 시트 규칙",
        "  - 키: begin(기초) service(당기근무원가) interest(이자비용/이자수익) benefits(급여지급) contrib(기여금)",
        "        demo(인구통계적가정) fin(재무적가정) exp(가정과실제의차이) past(과거근무원가) remeas(사외적립자산 재측정)",
        "        end(기말) total(합계) net(순확정급여부채) assets(사외적립자산) dbo(확정급여채무)",
        "        other:<원문> — 앱이 분류하지 못한 행. 롤포워드 합계에는 그대로 포함됩니다.",
        "  - 금액 부호는 보고서 표기 그대로(괄호=음수). 할인율·비율은 소수(4.973% → 0.04973).",
        "  - 민감도: 값1=상승, 값2=기준, 값3=하락.",
        "",
        "기초자료 명부 시트(당기재직자 / 전기재직자 / 당기퇴직자) — 선택, 녹색 탭",
        "  - 회사가 계리법인에 보낸 명부를 붙여 넣습니다. 감사인이 기초자료의 정확성·완전성을 직접 검증하는 데 씁니다.",
        "  - 1행 열이름은 바꾸지 마세요(열 순서는 바꿔도 됨). 빨간 머리=필수, 파란 머리=선택. 2행은 작성설명, 3행부터 입력.",
        "  - 날짜는 엑셀 날짜 형식(yyyy-mm-dd), 금액은 원 단위 숫자. 성별·직군·퇴사구분은 목록에서 선택.",
        "  - 직군은 보고서 Ⅲ-3 인원현황 구분(일반직/임원/계약직)과 같게 적어야 구분별 대사가 됩니다.",
        "  - 당기퇴직자: 한 사람이 퇴직연금과 회사에서 나눠 받았으면 두 지급액 칸에 각각 적습니다(지급 없으면 0).",
        "  - 명부 시트를 비워 두면 명부 관련 검증은 생략됩니다.",
    ]
    for ln in lines:
        ws.append([ln])
    ws["A1"].font = Font(bold=True, size=13)
    ws.column_dimensions["A"].width = 120


def read_info(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    info = {}
    if "기준정보" in wb.sheetnames:
        for row in wb["기준정보"].iter_rows(min_row=2, values_only=True):
            if row and row[0]:
                info[str(row[0]).strip()] = row[1]
    rows = []
    if "보고서값" in wb.sheetnames:
        for row in wb["보고서값"].iter_rows(min_row=2, values_only=True):
            if row and any(v is not None for v in row):
                rows.append(tuple((list(row) + [None] * 8)[:8]))
    return info, rows


def _num(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return v
    s = str(v).strip().replace(",", "")
    pct = s.endswith("%")
    s = s.rstrip("%")
    try:
        x = float(s)
    except ValueError:
        return None
    return x / 100 if pct else x


# ════════════════════════════════════════════════════════════════
# 검증 로직
# ════════════════════════════════════════════════════════════════
class Checks:
    def __init__(self):
        self.rows = []

    def _add(self, plan, area, item, basis, expected, reported, verdict, note="", fmt="amt"):
        diff = None
        rate = None
        if isinstance(expected, (int, float)) and isinstance(reported, (int, float)):
            diff = reported - expected
            rate = diff / abs(expected) if expected else None
        self.rows.append(dict(plan=plan, area=area, item=item, basis=basis, expected=expected,
                              reported=reported, diff=diff, rate=rate, verdict=verdict, note=note, fmt=fmt))

    def tie(self, plan, area, item, basis, expected, reported, note="", fmt="amt"):
        if expected is None or reported is None:
            return self._add(plan, area, item, basis, expected, reported, "자료없음", note, fmt)
        tol = RATIO_TOL if fmt != "amt" else TIE_TOL
        ok = abs(reported - expected) <= tol
        self._add(plan, area, item, basis, expected, reported, "일치" if ok else "불일치", note, fmt)

    def reason(self, plan, area, item, basis, expected, reported, tol, note="", fmt="amt"):
        if expected is None or reported is None:
            return self._add(plan, area, item, basis, expected, reported, "자료없음", note, fmt)
        if expected == 0:
            ok = abs(reported) <= TIE_TOL
        else:
            ok = abs(reported - expected) / abs(expected) <= tol
        self._add(plan, area, item, basis, expected, reported, "합리적" if ok else "추가검토",
                  (note + f" (허용오차 {tol:.0%})").strip(), fmt)

    def flag(self, plan, area, item, basis, ok, note="", value=None, fmt="amt", bad="불일치", good="일치"):
        self._add(plan, area, item, basis, None, value, good if ok else bad, note, fmt)

    def info(self, plan, area, item, basis, value, note="", fmt="amt", expected=None):
        self._add(plan, area, item, basis, expected, value, "참고", note, fmt)


def _g(tbl, key, c):
    v = tbl.get(key)
    if not v or len(v) <= c:
        return None
    return _num(v[c])


def _sum_except(tbl, c, exclude):
    tot, any_ = 0, False
    for k, v in tbl.items():
        if k in exclude:
            continue
        x = _num(v[c]) if v and len(v) > c else None
        if x is not None:
            tot += x
            any_ = True
    return tot if any_ else None


def _prior_fy_end(base, fiscal_month):
    """기준일 직전 결산일(기초일)."""
    def fy_end(y):
        return date(y, fiscal_month, calendar.monthrange(y, fiscal_month)[1])
    cand = fy_end(base.year)
    while cand >= base:
        cand = fy_end(cand.year - 1)
    return cand


def _interp(curve, years):
    pts = sorted((y, r) for _, y, r in curve if y is not None and r is not None)
    if not pts or years is None:
        return None
    if years <= pts[0][0]:
        return pts[0][1]
    for (y0, r0), (y1, r1) in zip(pts, pts[1:]):
        if y0 <= years <= y1:
            return r0 + (r1 - r0) * (years - y0) / (y1 - y0) if y1 != y0 else r0
    return pts[-1][1]


def run_checks(data, info):
    ck = Checks()
    base_date = data["meta"].get("기준일")
    if isinstance(base_date, datetime):
        base_date = base_date.date()
    fm = int(_num(info.get("결산월")) or 12)
    tol_int = _num(info.get("이자 합리성 허용오차")) or DEFAULT_INTEREST_TOL
    tol_rem = _num(info.get("재측정 합리성 허용오차")) or DEFAULT_REMEAS_TOL
    tol_exp = _num(info.get("경험조정 유의기준(기초DBO 대비)")) or DEFAULT_EXP_ADJ_TOL
    begin_date = _prior_fy_end(base_date, fm) if base_date else None
    t_cur = (base_date - begin_date).days / 365 if base_date else None

    for pk, pname in PLANS:
        P = data[pk]
        BS, PA, DBO, PL, OCI, AS = (P[t] for t in TABLES)
        if not BS and not DBO:
            continue
        cols = P["cols"]
        cname = lambda t, c: (cols.get(t, []) + ["당기", "전기"])[c] if len(cols.get(t, [])) > c else ("당기" if c == 0 else "전기")

        # 1. 재무상태표
        for c in (0, 1):
            if _g(BS, "net", c) is None:
                continue
            ck.tie(pname, "1.재무상태표", f"순확정급여부채 구성 합계 [{cname('BS', c)}]",
                   "사외적립자산 + 확정급여채무 + 자산인식상한효과 + 국민연금전환금 (보고서 부호)",
                   _sum_except(BS, c, {"net"}), _g(BS, "net", c))

        # 2. 사외적립자산 변동
        if PA:
            for c in (0, 1):
                if _g(PA, "end", c) is None:
                    continue
                ck.tie(pname, "2.사외적립자산", f"롤포워드 [{cname('PA', c)}]", "기초 + 이자수익 + 기여금 − 지급 ± 재측정 ± 기타 = 기말",
                       _sum_except(PA, c, {"end"}), _g(PA, "end", c))
                bsa = _g(BS, "assets", c)
                ck.tie(pname, "2.사외적립자산", f"변동표 기말 = 재무상태표 [{cname('BS', c)}]", "|재무상태표 사외적립자산|",
                       abs(bsa) if bsa is not None else None, _g(PA, "end", c))
            if _g(PA, "end", 1) is not None:
                ck.tie(pname, "2.사외적립자산", "당기 기초 = 전기 기말", "연속성", _g(PA, "end", 1), _g(PA, "begin", 0))

        # 3. 확정급여채무 변동
        if DBO:
            for c in (0, 1):
                if _g(DBO, "end", c) is None:
                    continue
                ck.tie(pname, "3.확정급여채무", f"롤포워드 [{cname('DBO', c)}]",
                       "기초 + 근무원가 + 이자비용 − 지급 ± 보험수리적손익 ± 과거근무원가 ± 기타 = 기말",
                       _sum_except(DBO, c, {"end"}), _g(DBO, "end", c))
                ck.tie(pname, "3.확정급여채무", f"변동표 기말 = 재무상태표 [{cname('BS', c)}]", "재무상태표 확정급여채무",
                       _g(BS, "dbo", c), _g(DBO, "end", c))
            if _g(DBO, "end", 1) is not None:
                ck.tie(pname, "3.확정급여채무", "당기 기초 = 전기 기말", "연속성", _g(DBO, "end", 1), _g(DBO, "begin", 0))

        # 4. 당기손익
        if PL:
            pl_cols = [0]
            # 연차 보고서처럼 손익표 전기열이 변동표 전기열과 같은 기간이면 전기도 대사
            if len(cols.get("PL", [])) > 1 and len(cols.get("DBO", [])) > 1 and cols["PL"][1] == cols["DBO"][1]:
                pl_cols.append(1)
            for c in pl_cols:
                tag = f"[{cname('PL', c)}]"
                ck.tie(pname, "4.당기손익", f"당기근무원가 = 변동표 {tag}", "DBO 변동표 당기근무원가",
                       _g(DBO, "service", c), _g(PL, "service", c))
                if "past" in PL:
                    ck.tie(pname, "4.당기손익", f"과거근무원가·정산손익 = 변동표 {tag}", "DBO 변동표 과거근무원가",
                           _g(DBO, "past", c) or 0, _g(PL, "past", c))
                if "net_interest" in PL:
                    exp_ni = (_g(DBO, "interest", c) or 0) - ((_g(PA, "interest", c) or 0) if PA else 0)
                    ck.tie(pname, "4.당기손익", f"순이자 = 이자비용 − 이자수익 {tag}", "DBO 이자비용 − 사외적립자산 이자수익",
                           exp_ni, _g(PL, "net_interest", c))
                for k, nm in (("demo", "인구통계적가정"), ("fin", "재무적가정"), ("exp", "가정과 실제의 차이")):
                    if k in PL:  # 기타장기종업원급여는 재측정요소도 당기손익
                        ck.tie(pname, "4.당기손익", f"{nm} 손익 = 변동표 {tag}", "DBO 변동표", _g(DBO, k, c), _g(PL, k, c))
            for c in (0, 1):
                if _g(PL, "total", c) is not None:
                    ck.tie(pname, "4.당기손익", f"확정급여원가 합계 [{cname('PL', c)}]", "구성항목 합계",
                           _sum_except(PL, c, {"total"}), _g(PL, "total", c))

        # 5. 기타포괄손익
        if OCI:
            oci_cols = [0]
            if len(cols.get("OCI", [])) > 1 and len(cols.get("DBO", [])) > 1 and cols["OCI"][1] == cols["DBO"][1]:
                oci_cols.append(1)
            for c in oci_cols:
                tag = f"[{cname('OCI', c)}]"
                for k, nm in (("demo", "인구통계적가정"), ("fin", "재무적가정"), ("exp", "가정과 실제의 차이")):
                    ck.tie(pname, "5.기타포괄손익", f"{nm} 손익 = 변동표 {tag}", "DBO 변동표", _g(DBO, k, c), _g(OCI, k, c))
                if PA and "remeas" in OCI:
                    pr = _g(PA, "remeas", c)
                    ck.tie(pname, "5.기타포괄손익", f"사외적립자산 재측정 = 변동표 {tag}", "−(사외적립자산 변동표 재측정) — 자산 감소는 OCI 손실",
                           -pr if pr is not None else None, _g(OCI, "remeas", c))
            for c in (0, 1):
                if _g(OCI, "total", c) is not None:
                    ck.tie(pname, "5.기타포괄손익", f"재측정요소 합계 [{cname('OCI', c)}]", "구성항목 합계",
                           _sum_except(OCI, c, {"total"}), _g(OCI, "total", c))

        # 6. 민감도
        base_dbo = _g(BS, "dbo", 0)
        for sub, S in P["SENS"].items():
            nm = {"disc": "할인율", "wage": "임금상승률"}.get(sub, sub)
            dbo3, chg3, rat3 = S.get("dbo") or [None] * 3, S.get("chg") or [None] * 3, S.get("ratio") or [None] * 3
            dbo3 = [_num(x) for x in dbo3]
            ck.tie(pname, "6.민감도", f"{nm} 기준 DBO = 기말 DBO", "재무상태표 확정급여채무", base_dbo, dbo3[1])
            for i, nm2 in ((0, "상승"), (2, "하락")):
                if dbo3[i] is None or base_dbo is None:
                    continue
                ck.tie(pname, "6.민감도", f"{nm} {nm2} 변화량", "변동 후 DBO − 기준 DBO", dbo3[i] - base_dbo, _num(chg3[i]))
                ck.tie(pname, "6.민감도", f"{nm} {nm2} 비율", "변동 후 DBO ÷ 기준 DBO", dbo3[i] / base_dbo, _num(rat3[i]), fmt="pct")
            if dbo3[0] is not None and dbo3[2] is not None and base_dbo:
                up, dn = dbo3[0] - base_dbo, dbo3[2] - base_dbo
                if sub == "disc":
                    ck.flag(pname, "6.민감도", "할인율 방향성", "할인율 상승 → DBO 감소, 하락 → 증가", up < 0 < dn,
                            "방향이 반대면 민감도표 오류 가능성", value=up)
                    ck.flag(pname, "6.민감도", "할인율 볼록성", "|하락 시 증가폭| > |상승 시 감소폭| (채권 볼록성)",
                            abs(dn) > abs(up), "일반적 형태가 아니면 계리법인에 산출근거 질의", value=dn - (-up),
                            bad="추가검토", good="합리적")
                    dur = (dn - up) / 2 / base_dbo / (S.get("shift") or 0.01)
                    ck.info(pname, "6.민감도", "민감도로 역산한 듀레이션(년)", "(하락 변화량 − 상승 변화량) ÷ 2 ÷ 기준DBO ÷ 변동폭",
                            round(dur, 2), "만기구성표 가중평균만기와 비교 참고", fmt="num",
                            expected=P["MAT"].get("wam"))
                elif sub == "wage":
                    ck.flag(pname, "6.민감도", "임금상승률 방향성", "임금상승률 상승 → DBO 증가, 하락 → 감소", dn < 0 < up,
                            "방향이 반대면 민감도표 오류 가능성", value=up)

        # 7. 만기구성
        M = P["MAT"]
        if M["items"]:
            s = sum(_num(v) or 0 for _, v in M["items"])
            ck.tie(pname, "7.만기구성", "만기별 금액 합계", "구간별 금액 합계 = 합계행", s, _num(M["total"]))
            ck.tie(pname, "7.만기구성", "만기 합계 = 기말 DBO", "재무상태표 확정급여채무", base_dbo, _num(M["total"]))

        # 8. 이자비용·이자수익 합리성
        for c in (0, 1):
            r_b = _g(AS, "discount", 1) if c == 0 else _num(info.get(f"전전기말 할인율({pname})"))
            t = t_cur if c == 0 else 1.0
            if r_b is not None and r_b > 0.5:   # 4.5 처럼 % 없이 입력한 경우
                r_b = r_b / 100
            col = cname("DBO", c)
            if c == 1 and r_b is None:
                if DBO and _g(DBO, "interest", 1) is not None:
                    ck._add(pname, "8.이자 합리성", f"이자비용 재계산 [{col}]", "전전기말 할인율 미입력 — 기준정보에 입력 시 검토",
                            None, _g(DBO, "interest", 1), "자료없음")
                continue
            if r_b is None or t is None or not DBO:
                continue
            ben = abs(_g(DBO, "benefits", c) or 0)
            exp_i = r_b * t * ((_g(DBO, "begin", c) or 0) - ben / 2)
            ck.reason(pname, "8.이자 합리성", f"이자비용 재계산 [{col}]",
                      f"전기말 할인율 {r_b:.3%} × 기간 {t:.4f}년 × (기초DBO − 지급액÷2) — 지급은 기중 평균 발생 가정",
                      round(exp_i), _g(DBO, "interest", c), tol_int)
            if PA and _g(PA, "interest", c) is not None:
                pben = abs(_g(PA, "benefits", c) or 0)
                contrib = _g(PA, "contrib", c) or 0
                exp_a = r_b * t * ((_g(PA, "begin", c) or 0) + (contrib - pben) / 2)
                ck.reason(pname, "8.이자 합리성", f"이자수익 재계산 [{cname('PA', c)}]",
                          f"전기말 할인율 {r_b:.3%} × 기간 {t:.4f}년 × (기초자산 + (기여금 − 지급)÷2) — 기준서 문단 123: 할인율과 동일 이율",
                          round(exp_a), _g(PA, "interest", c), tol_int)

        # 9. 재무적가정 변동 보험수리적손익 합리성 (당기만 — 민감도는 당기말 기준만 공시)
        if DBO and "disc" in P["SENS"] and _g(AS, "discount", 0) is not None and _g(AS, "discount", 1) is not None:
            S = P["SENS"]["disc"]
            sh = S.get("shift") or 0.01
            d3 = [_num(x) for x in (S.get("dbo") or [None] * 3)]
            if None not in d3:
                up, dn = d3[0] - d3[1], d3[2] - d3[1]
                a, b = (up - dn) / 2, (up + dn) / 2
                x = (_g(AS, "discount", 0) - _g(AS, "discount", 1)) / sh
                eff_d = a * x - b * x * x
                eff_w, note_w = 0, "임금상승률 민감도 미공시 → 할인율 효과만 반영"
                W = P["SENS"].get("wage")
                if W and _g(AS, "wage", 0) is not None and _g(AS, "wage", 1) is not None:
                    w3 = [_num(v) for v in (W.get("dbo") or [None] * 3)]
                    if None not in w3:
                        wu, wd = w3[0] - w3[1], w3[2] - w3[1]
                        y = (_g(AS, "wage", 0) - _g(AS, "wage", 1)) / (W.get("shift") or 0.01)
                        eff_w = (wu - wd) / 2 * y - (wu + wd) / 2 * y * y
                        note_w = f"할인율 효과 {eff_d:,.0f} + 임금상승률 효과 {eff_w:,.0f}"
                expected = round(eff_d + eff_w)
                ck.reason(pname, "9.재측정 합리성", "재무적가정 변동 보험수리적손익 재추정",
                          f"할인율 {_g(AS, 'discount', 1):.3%}→{_g(AS, 'discount', 0):.3%}, 임금상승률 "
                          f"{(_g(AS, 'wage', 1) or 0):.2%}→{(_g(AS, 'wage', 0) or 0):.2%}; 당기말 민감도를 2차식 f(Δ)=aΔ+bΔ²로 보간, 손익 = −f(−Δ)",
                          expected, _g(DBO, "fin", 0), tol_rem,
                          note_w + "; 승급률표 등 다른 재무적가정 변경분은 미반영")
                dr = _g(AS, "discount", 0) - _g(AS, "discount", 1)
                fin = _g(DBO, "fin", 0)
                if fin is not None and abs(dr) > 1e-9:
                    ck.flag(pname, "9.재측정 합리성", "할인율 변동과 손익 방향", "할인율 상승 → 보험수리적이익(−), 하락 → 손실(+)",
                            (dr > 0 and fin < 0) or (dr < 0 and fin > 0), "임금상승률 변동이 더 크면 반대일 수 있음",
                            value=fin, bad="추가검토", good="합리적")

        # 10. 경험조정 등 분석적 검토
        if DBO:
            for c in (0, 1):
                bg, ex = _g(DBO, "begin", c), _g(DBO, "exp", c)
                if bg and ex is not None:
                    ratio = ex / bg
                    ck._add(pname, "10.분석적 검토", f"가정과 실제의 차이(경험조정) 규모 [{cname('DBO', c)}]",
                            f"경험조정 ÷ 기초DBO, 유의기준 {tol_exp:.0%}", None, ratio,
                            "합리적" if abs(ratio) <= tol_exp else "추가검토",
                            "유의적이면 재직자 명부(입사일·급여·중간정산)·퇴직자 자료 오류 여부를 계리법인에 질의", fmt="pct")
                if _g(DBO, "demo", c):
                    ck.info(pname, "10.분석적 검토", f"인구통계적가정 변동 손익 발생 [{cname('DBO', c)}]",
                            "퇴직률·사망률 기초율 변경 사유 확인", _g(DBO, "demo", c))
                if _g(DBO, "past", c):
                    ck.info(pname, "10.분석적 검토", f"과거근무원가·정산 손익 발생 [{cname('DBO', c)}]",
                            "퇴직금 규정 개정·제도 축소·DC전환 여부를 이사회의사록·규정으로 확인", _g(DBO, "past", c))
            if PA and _g(DBO, "benefits", 0) is not None and _g(PA, "benefits", 0) is not None:
                direct = abs(_g(DBO, "benefits", 0)) - abs(_g(PA, "benefits", 0))
                ck.info(pname, "10.분석적 검토", "회사 직접지급 퇴직금(추정)", "|DBO 지급액| − |사외적립자산 지급액|", direct,
                        "분개장 퇴직금 지급액과 비교(기준정보 입력 시 13번에서 대사)")
            sc0, sc_pl1 = _g(DBO, "service", 0), _g(PL, "service", 1) if PL else None
            if sc0 is not None and sc_pl1:
                ck.info(pname, "10.분석적 검토", "당기근무원가 전기 비교기간 대비 증감률",
                        f"당기 ÷ 손익표 비교열({cname('PL', 1)}) − 1", sc0 / sc_pl1 - 1,
                        "인원·임금 변동과 방향이 맞는지 확인", fmt="pct")

    # 11. 기초율(승급률·퇴직률·사망률)
    NAMES = {"promotion": "승급률", "turnover": "퇴직률", "mortality": "사망률"}
    for pk, pname in PLANS:
        AS, DBO = data[pk]["ASSUMP"], data[pk]["DBO"]
        if not any(k in AS for k in NAMES):
            continue
        changed = {}
        for k, nm in NAMES.items():
            v = AS.get(k)
            if not v:
                continue
            cur, pri = (str(x).strip() if x not in (None, "") else None for x in (list(v) + [None, None])[:2])
            changed[k] = cur is not None and pri is not None and cur != pri
            ck._add(pname, "11.기초율", f"{nm} 적용기준 당기말 vs 전기말", f"당기말 '{cur}' / 전기말 '{pri}'", None,
                    "변경" if changed[k] else "동일", "참고",
                    "승급률은 재무적가정(9번 재추정에 미반영)" if k == "promotion" else "", fmt="text")
        demo = _g(DBO, "demo", 0)
        if demo is not None and ("turnover" in changed or "mortality" in changed):
            demo_changed = changed.get("turnover") or changed.get("mortality")
            ok = (demo_changed and demo != 0) or (not demo_changed and demo == 0)
            ck.flag(pname, "11.기초율", "퇴직률·사망률 변경 여부 ↔ 인구통계적가정 손익",
                    "기초율이 동일하면 인구통계적가정 변동 손익 0, 변경되면 손익 발생", ok,
                    "불일치 시 손익 구분(인구통계적 vs 경험조정) 오류 가능성 — 계리법인 질의",
                    value=demo, bad="추가검토", good="합리적")
        if changed.get("promotion"):
            ck.info(pname, "11.기초율", "승급률 기준 변경", "재무적가정 손익 재추정(9번)은 할인율·임금상승률만 반영",
                    _g(DBO, "fin", 0), "9번 차이가 크면 승급률 변경 효과일 수 있음")
    AR = data.get("age_rates") or {}
    for nm, basis in (data.get("rate_basis") or {}).items():
        ck.info("공통", "11.기초율", f"{nm} 산출근거", "Ⅲ.보험수리적가정 세부내역", basis,
                "보험개발원 참조율 사용 시 회사 실제 경험률과 괴리 여부 검토(최근 3~5년 퇴직자 통계)", fmt="text")
    for nm, tbl in AR.items():
        vals = [v for v in tbl.values() if v is not None]
        if vals:
            ck.flag("공통", "11.기초율", f"{nm} 범위(0~100%)", f"예시연령 {min(tbl)}~{max(tbl)}세",
                    all(0 <= v < 1 for v in vals), value=max(vals), fmt="pct")
    for nm in [k for k in AR if k.startswith("사망률")]:
        ages = sorted(AR[nm])
        inc = all(AR[nm][a] <= AR[nm][b] for a, b in zip(ages, ages[1:]))
        ck.flag("공통", "11.기초율", f"{nm} 연령 증가에 따라 증가", "사망률은 연령이 높을수록 높아야 함", inc,
                value=AR[nm][ages[-1]], fmt="pct", bad="추가검토", good="합리적")
    m, f = AR.get("사망률(남)"), AR.get("사망률(여)")
    if m and f:
        common = [a for a in m if a in f]
        ck.flag("공통", "11.기초율", "사망률 남 ≥ 여", "모든 예시연령에서 남자 사망률이 여자 이상",
                all(m[a] >= f[a] for a in common), bad="추가검토", good="합리적", fmt="text",
                value=f"{len(common)}개 연령")
    T = AR.get("퇴직률")
    if T:
        ages = sorted(T)
        ck.info("공통", "11.기초율", "퇴직률 연령별 추세", f"{ages[0]}세 {T[ages[0]]:.2%} → {ages[-1]}세 {T[ages[-1]]:.2%}",
                "감소" if T[ages[-1]] < T[ages[0]] else "증가", "일반적으로 저연령 퇴직률이 높음", fmt="text")
        cen = data["census"].get("일반직")
        actual = _num(info.get("당기 실제 퇴직자 수(일반직)"))
        if cen and _num(cen[0]) and _num(cen[1]) and t_cur:
            n, age = _num(cen[0]), _num(cen[1])
            rate = _interp([(None, a, T[a]) for a in ages], age)
            base_n = n + (actual or 0)   # 기초 인원 근사 = 기준일 인원 + 당기 퇴직자
            exp_leavers = base_n * rate * t_cur
            note = (f"평균연령 {age}세 가정퇴직률 {rate:.2%}(예시연령 보간) × 인원 {base_n:,.0f} × 기간 {t_cur:.4f}년 — "
                    "연령분포를 모르는 근사치라 0.5~2배 범위면 합리적으로 봄")
            if actual is None:
                ck._add("공통", "11.기초율", "실제 퇴직자 수 vs 가정 퇴직률 기대 퇴직자 수(일반직)", note,
                        round(exp_leavers, 1), None, "자료없음",
                        "기준정보 '당기 실제 퇴직자 수(일반직)' 입력 시 비교", fmt="num")
            else:
                ok = exp_leavers > 0 and 0.5 <= actual / exp_leavers <= 2
                ck._add("공통", "11.기초율", "실제 퇴직자 수 vs 가정 퇴직률 기대 퇴직자 수(일반직)", note,
                        round(exp_leavers, 1), actual, "합리적" if ok else "추가검토",
                        "괴리가 크면 참조퇴직률 대신 회사 경험률 적용 필요성 검토, 경험조정 손익 방향과 비교", fmt="num")

    # 12. 할인율
    D = data["disc_detail"]
    spot = D.get("spot") or []
    for pk, pname in PLANS:
        r = _g(data[pk]["ASSUMP"], "discount", 0)
        if r is None:
            continue
        rd = _num(D.get(pk))
        if rd is not None:
            ck.tie(pname, "12.할인율", "주석 할인율 = 세부내역 할인율", "Ⅲ.보험수리적가정 세부내역", rd, r, fmt="pct")
        if spot:
            rates = [x[2] for x in spot if x[2] is not None]
            ck.flag(pname, "12.할인율", "할인율이 수익률곡선 범위 안", f"Spot {min(rates):.3%} ~ {max(rates):.3%}",
                    min(rates) <= r <= max(rates), "범위 밖이면 할인율 산출근거 질의", value=r, fmt="pct",
                    bad="추가검토", good="합리적")
            for yrs, lab in ((D.get("expected_service"), "기대잔존근무년수"), (data["pb"]["MAT"].get("wam"), "가중평균만기")):
                yrs = _num(yrs)
                if yrs and pk == "pb":
                    ck.info(pname, "12.할인율", f"{lab} {yrs}년 Spot 금리(선형보간)",
                            "단일할인율은 현금흐름 가중이라 장기구간 금리 영향으로 이보다 높을 수 있음",
                            r, fmt="pct", expected=_interp(spot, yrs))
    if D.get("rating"):
        ck.info("공통", "12.할인율", "할인율 산정 채권 신용등급", "기준서 문단 83: 우량회사채(통상 AA 이상) 시장수익률",
                D.get("rating"), "외부 금리(채권평가사 공시)와 기준일 일치 여부는 별도 확인", fmt="text")

    # 13. 인원현황
    cen = {k: [_num(x) for x in v] for k, v in data["census"].items()}
    total = cen.get("합계")
    parts = [v for k, v in cen.items() if k != "합계"]
    if total and parts:
        n = sum(v[0] or 0 for v in parts)
        ck.tie("공통", "13.인원현황", "구분별 인원 합계", "일반직+임원+계약직 = 합계", n, total[0], fmt="num")
        ck.tie("공통", "13.인원현황", "평균임금 합계", "구분별 합계 = 합계행", sum(v[3] or 0 for v in parts), total[3])
        if n:
            for i, nm in ((1, "평균연령"), (2, "평균근속년수")):
                wavg = sum((v[0] or 0) * (v[i] or 0) for v in parts) / n
                ok = total[i] is not None and abs(wavg - total[i]) <= 0.15
                ck._add("공통", "13.인원현황", f"{nm} 가중평균", "Σ(인원×평균) ÷ 총인원 ≈ 합계행(반올림 0.15 허용)",
                        round(wavg, 2), total[i], "일치" if ok else "불일치", fmt="num")
    if total:
        ck.tie("공통", "13.인원현황", "회사 제출 재직자 수", "기준정보 입력값 vs 보고서", _num(info.get("회사 제출 재직자 수")), total[0], fmt="num")
        ck.tie("공통", "13.인원현황", "회사 제출 평균임금 합계", "기준정보 입력값 vs 보고서", _num(info.get("회사 제출 평균임금 합계")), total[3])

    # 14. 회사계상·외부증빙 대사
    pb, olb = data["pb"], data["olb"]
    neg = lambda v: -v if v is not None else None
    absn = lambda v: abs(v) if v is not None else None
    pairs = [
        ("퇴직급여", "회사계상 확정급여채무(퇴직급여)", _g(pb["BS"], "dbo", 0)),
        ("퇴직급여", "회사계상 사외적립자산", absn(_g(pb["BS"], "assets", 0))),
        ("퇴직급여", "회사계상 순확정급여부채", _g(pb["BS"], "net", 0)),
        ("퇴직급여", "회사계상 당기손익 확정급여원가", _g(pb["PL"], "total", 0)),
        ("퇴직급여", "회사계상 재측정요소(OCI, 세전)", _g(pb["OCI"], "total", 0)),
        ("기타장기종업원급여", "회사계상 기타장기종업원급여부채", _g(olb["BS"], "dbo", 0)),
        ("기타장기종업원급여", "회사계상 기타장기종업원급여 비용", _g(olb["PL"], "total", 0)),
        ("퇴직급여", "전기 감사받은 확정급여채무", _g(pb["BS"], "dbo", 1)),
        ("퇴직급여", "전기 감사받은 사외적립자산", absn(_g(pb["BS"], "assets", 1))),
        ("퇴직급여", "사외적립자산 기말잔액(운용사 잔고증명)", _g(pb["PA"], "end", 0)),
        ("퇴직급여", "사외적립자산 지급액(운용사 확인)", absn(_g(pb["PA"], "benefits", 0))),
        ("퇴직급여", "기여금 납부액(분개장)", _g(pb["PA"], "contrib", 0)),
    ]
    dbo_b, pa_b = _g(pb["DBO"], "benefits", 0), _g(pb["PA"], "benefits", 0)
    if dbo_b is not None:
        pairs.append(("퇴직급여", "퇴직금 회사 직접지급액(분개장)", abs(dbo_b) - abs(pa_b or 0)))
    for plan, lab, rep in pairs:
        if rep is None:
            continue
        ck.tie(plan, "14.회사계상 대사", lab, "기준정보 입력값(회사·외부증빙) vs 계리보고서", _num(info.get(lab)), rep,
               "보고서값 − 회사값" if info.get(lab) not in (None, "") else "기준정보 미입력")
    return ck.rows, {"base": base_date, "begin": begin_date, "t": t_cur}


# ════════════════════════════════════════════════════════════════
# 출력
# ════════════════════════════════════════════════════════════════
VERDICT_FILL = {"불일치": BAD_FILL, "추가검토": WARN_FILL, "일치": OK_FILL, "합리적": OK_FILL}


def _fmt_cell(cell, v, fmt):
    cell.value = v
    if isinstance(v, (int, float)):
        cell.number_format = {"amt": AMT_FMT, "pct": PCT_FMT, "num": "#,##0.00"}.get(fmt, "General")


def write_output(path, company, data, rows, period, name_pairs=None):
    wb = openpyxl.Workbook()

    # ── 검증요약 ──
    ws = wb.active
    ws.title = "검증요약"
    meta = data["meta"]
    ws["A1"] = f"K-IFRS 1019 확정급여채무 계리보고서 검증 — {company}"
    ws["A1"].font = Font(bold=True, size=14)
    info_rows = [
        ("평가기준일", meta.get("기준일")), ("기초일(직전 결산일)", period.get("begin")),
        ("당기 경과기간(년)", round(period["t"], 4) if period.get("t") else None),
        ("계리법인", meta.get("계리법인")), ("보고서일자", meta.get("보고서일자")),
        ("평가방법", "예측단위적립방식(PUC) — 앱은 DBO를 재계산하지 않고 보고서 정합성·가정 합리성을 검토"),
    ]
    r = 3
    for k, v in info_rows:
        ws.cell(row=r, column=1, value=k).font = Font(bold=True)
        c = ws.cell(row=r, column=2, value=v)
        if isinstance(v, (date, datetime)):
            c.number_format = "yyyy-mm-dd"
        r += 1

    r += 1
    ws.cell(row=r, column=1, value="판정별 건수").font = Font(bold=True, size=12)
    r += 1
    for i, h in enumerate(["판정", "건수", "의미"], 1):
        ws.cell(row=r, column=i, value=h)
    _style_header(ws, r, 3)
    meaning = {"일치": "산술·연결 검증 통과", "불일치": "보고서 내부 또는 회사계상과 숫자가 다름 — 계리법인/회사 확인 필요",
               "합리적": "분석적 절차 기대값 허용오차 이내", "추가검토": "기대값과 차이가 큼 — 원인 질의·문서화 필요",
               "참고": "판정 없이 감사인 판단용 정보", "자료없음": "보고서·기준정보에 값이 없어 생략"}
    for v in ["불일치", "추가검토", "일치", "합리적", "참고", "자료없음"]:
        r += 1
        ws.cell(row=r, column=1, value=v).fill = VERDICT_FILL.get(v, PatternFill())
        ws.cell(row=r, column=2, value=sum(1 for x in rows if x["verdict"] == v))
        ws.cell(row=r, column=3, value=meaning[v])

    r += 2
    ws.cell(row=r, column=1, value="주요 수치").font = Font(bold=True, size=12)
    r += 1
    hdr = ["구분", "항목", "당기", "전기"]
    for i, h in enumerate(hdr, 1):
        ws.cell(row=r, column=i, value=h)
    _style_header(ws, r, 4)
    for pk, pname in PLANS:
        P = data[pk]
        if not P["BS"]:
            continue
        items = [("확정급여채무", P["BS"].get("dbo"), "amt"), ("사외적립자산", P["BS"].get("assets"), "amt"),
                 ("순확정급여부채(자산)", P["BS"].get("net"), "amt"),
                 ("당기손익 확정급여원가", P["PL"].get("total"), "amt"),
                 ("기타포괄손익 재측정요소", P["OCI"].get("total"), "amt"),
                 ("할인율", P["ASSUMP"].get("discount"), "pct"), ("임금상승률", P["ASSUMP"].get("wage"), "pct")]
        for nm, vals, f in items:
            if not vals:
                continue
            r += 1
            ws.cell(row=r, column=1, value=pname)
            ws.cell(row=r, column=2, value=nm)
            for j in (0, 1):
                _fmt_cell(ws.cell(row=r, column=3 + j), _num(vals[j]) if len(vals) > j else None, f)
    r += 1
    ws.cell(row=r, column=1, value="※ 손익·OCI의 전기 열은 보고서 비교기간(분기·반기 보고서는 전기 동기) 기준").font = Font(italic=True, color="808080")

    issues = [x for x in rows if x["verdict"] in ("불일치", "추가검토")]
    r += 2
    ws.cell(row=r, column=1, value=f"확인 필요 항목 ({len(issues)}건)").font = Font(bold=True, size=12, color="C00000")
    for x in issues:
        r += 1
        ws.cell(row=r, column=1, value=x["verdict"]).fill = VERDICT_FILL[x["verdict"]]
        ws.cell(row=r, column=2, value=f"[{x['plan']}] {x['area']} — {x['item']}")
        _fmt_cell(ws.cell(row=r, column=3), x["diff"] if x["diff"] is not None else x["reported"], x["fmt"])
        ws.cell(row=r, column=4, value=x["note"])
    for col, w in zip("ABCD", (26, 60, 20, 60)):
        ws.column_dimensions[col].width = w

    # ── 검증결과 ──
    ws = wb.create_sheet("검증결과")
    hdr = ["번호", "구분", "검증영역", "검증항목", "산식·근거", "기대값(재계산)", "보고서값", "차이(보고서−기대)", "차이율", "판정", "비고"]
    ws.append(hdr)
    _style_header(ws, 1, len(hdr))
    for i, x in enumerate(rows, 1):
        ws.append([i, x["plan"], x["area"], x["item"], x["basis"], None, None, None, None, x["verdict"], x["note"]])
        rr = ws.max_row
        _fmt_cell(ws.cell(row=rr, column=6), x["expected"], x["fmt"])
        _fmt_cell(ws.cell(row=rr, column=7), x["reported"], x["fmt"])
        _fmt_cell(ws.cell(row=rr, column=8), x["diff"], x["fmt"])
        if x["rate"] is not None and x["fmt"] == "amt":
            _fmt_cell(ws.cell(row=rr, column=9), x["rate"], "pct")
        f = VERDICT_FILL.get(x["verdict"])
        for c in range(1, len(hdr) + 1):
            cell = ws.cell(row=rr, column=c)
            cell.border = BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=c in (4, 5, 11))
            if f and c == 10:
                cell.fill = f
    for col, w in zip("ABCDEFGHIJK", (6, 16, 16, 38, 52, 17, 17, 17, 9, 9, 50)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:K{ws.max_row}"

    # ── 보고서추출값 ──
    ws = wb.create_sheet("보고서추출값")
    r = 1
    for pk, pname in PLANS:
        P = data[pk]
        for tb in TABLES:
            T = P[tb]
            if not T:
                continue
            cols = P["cols"].get(tb, ["당기", "전기"])
            ws.cell(row=r, column=1, value=f"{pname} — {TABLE_NAMES[tb]}").font = Font(bold=True)
            ws.cell(row=r, column=1).fill = SUB_FILL
            r += 1
            for i, h in enumerate(["항목(보고서 원문)", "키"] + list(cols), 1):
                ws.cell(row=r, column=i, value=h)
            _style_header(ws, r, 2 + len(cols))
            for key, vals in T.items():
                r += 1
                ws.cell(row=r, column=1, value=P["labels"].get(tb, {}).get(key, key))
                ws.cell(row=r, column=2, value=key)
                for j, v in enumerate(vals[:2]):
                    if isinstance(v, str) and _num(v) is None:
                        ws.cell(row=r, column=3 + j, value=v)
                        continue
                    v = _num(v)
                    _fmt_cell(ws.cell(row=r, column=3 + j), v, "pct" if tb == "ASSUMP" and v is not None and abs(v) < 1 else "amt")
            r += 2
        for sub, S in P["SENS"].items():
            ws.cell(row=r, column=1, value=f"{pname} — 민감도({ {'disc': '할인율', 'wage': '임금상승률'}.get(sub, sub)}, 변동폭 {S.get('shift', 0.01):.2%}p)").font = Font(bold=True)
            ws.cell(row=r, column=1).fill = SUB_FILL
            r += 1
            for i, h in enumerate(["항목", "키", "상승", "기준", "하락"], 1):
                ws.cell(row=r, column=i, value=h)
            _style_header(ws, r, 5)
            for key, lab in (("dbo", "확정급여채무"), ("chg", "변화량"), ("ratio", "기말채무 대비 비율")):
                if not S.get(key):
                    continue
                r += 1
                ws.cell(row=r, column=1, value=lab)
                ws.cell(row=r, column=2, value=key)
                for j, v in enumerate(S[key][:3]):
                    _fmt_cell(ws.cell(row=r, column=3 + j), _num(v), "pct" if key == "ratio" else "amt")
            r += 2
    for col, w in zip("ABCDE", (50, 14, 20, 20, 20)):
        ws.column_dimensions[col].width = w

    # ── 만기·인원·할인율곡선 ──
    ws = wb.create_sheet("만기·인원·할인율")
    r = 1
    M = data["pb"]["MAT"]
    if M["items"]:
        ws.cell(row=r, column=1, value="퇴직급여 만기별 확정급여채무").font = Font(bold=True)
        r += 1
        for i, h in enumerate(["만기", "금액", "구성비"], 1):
            ws.cell(row=r, column=i, value=h)
        _style_header(ws, r, 3)
        tot = _num(M["total"]) or 0
        for lab, v in M["items"] + [("합계", M["total"])]:
            r += 1
            ws.cell(row=r, column=1, value=lab)
            _fmt_cell(ws.cell(row=r, column=2), _num(v), "amt")
            if tot:
                _fmt_cell(ws.cell(row=r, column=3), (_num(v) or 0) / tot, "pct")
        r += 1
        ws.cell(row=r, column=1, value=f"가중평균만기 {M.get('wam')}년")
        r += 2
    if data["census"]:
        ws.cell(row=r, column=1, value="재직자 현황(보고서)").font = Font(bold=True)
        r += 1
        for i, h in enumerate(["구분", "인원", "평균연령", "평균근속", "평균임금 합"], 1):
            ws.cell(row=r, column=i, value=h)
        _style_header(ws, r, 5)
        for k, v in data["census"].items():
            r += 1
            ws.cell(row=r, column=1, value=k)
            for j, x in enumerate(v[:4]):
                _fmt_cell(ws.cell(row=r, column=2 + j), _num(x), "amt" if j == 3 else "num")
        r += 2
    D = data["disc_detail"]
    if D.get("spot"):
        ws.cell(row=r, column=1, value=f"할인율 수익률곡선 (채권등급 {D.get('rating', '')})").font = Font(bold=True)
        r += 1
        for i, h in enumerate(["만기(Spot)", "년수", "Spot Rate", "", "만기(YTM)", "년수", "YTM"], 1):
            ws.cell(row=r, column=i, value=h)
        _style_header(ws, r, 7)
        n = max(len(D["spot"]), len(D.get("ytm", [])))
        for i in range(n):
            r += 1
            if i < len(D["spot"]):
                lab, y, rt = D["spot"][i]
                ws.cell(row=r, column=1, value=lab)
                _fmt_cell(ws.cell(row=r, column=2), _num(y), "num")
                _fmt_cell(ws.cell(row=r, column=3), _num(rt), "pct")
            if i < len(D.get("ytm", [])):
                lab, y, rt = D["ytm"][i]
                ws.cell(row=r, column=5, value=lab)
                _fmt_cell(ws.cell(row=r, column=6), _num(y), "num")
                _fmt_cell(ws.cell(row=r, column=7), _num(rt), "pct")
        r += 2
    AR = data.get("age_rates") or {}
    if AR:
        ws.cell(row=r, column=1, value="예시연령별 기초율(보고서 Ⅲ-4-(3))").font = Font(bold=True)
        r += 1
        names = list(AR)
        for i, h in enumerate(["예시연령"] + names, 1):
            ws.cell(row=r, column=i, value=h)
        _style_header(ws, r, 1 + len(names))
        for age in sorted({a for t in AR.values() for a in t}):
            r += 1
            ws.cell(row=r, column=1, value=age)
            for j, nm in enumerate(names):
                ws.cell(row=r, column=2 + j, value=AR[nm].get(age)).number_format = "0.000%"
        r += 1
        for nm, txt in (data.get("rate_basis") or {}).items():
            r += 1
            ws.cell(row=r, column=1, value=f"{nm} 근거")
            ws.cell(row=r, column=2, value=txt)
    for col, w in zip("ABCDEFG", (26, 18, 14, 14, 18, 10, 12)):
        ws.column_dimensions[col].width = w

    if name_pairs:
        restore_names_in_workbook(wb, name_pairs)
    wb.save(path)


# ════════════════════════════════════════════════════════════════
# 실행
# ════════════════════════════════════════════════════════════════
# ── 대체어(비식별) 복원 ─────────────────────────────────────────
# 보안상 회사명 등을 바꿔 놓은 PDF(예: 'T사')를 쓸 때, 결과물에는 실제 이름이 나오도록
# input_data/actuarial_<회사>_names.xlsx 의 [대체목록]으로 되돌린다.
# 형식은 pdf_redactor 규칙 파일과 같음(원문 | 대체어 | 사용 | 비고) — 그 규칙 파일을 복사해 써도 된다.
NAME_SHEET = "대체목록"


def names_path(key):
    return os.path.join(INPUT_DIR, f"actuarial_{key}_names.xlsx")


def create_names_template(path, aliases=()):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = NAME_SHEET
    ws.append(["원문", "대체어", "사용", "비고"])
    _style_header(ws, 1, 4)
    for a in aliases:
        ws.append(["", a, "Y", "PDF에 표기된 대체어 — '원문'에 실제 이름 입력"])
    ws.append([])
    ws.append(["※ 원문=실제 이름, 대체어=PDF(보고서)에 바뀌어 적힌 이름. 결과 파일의 대체어를 원문으로 되돌립니다."])
    ws.append(["※ 사용이 N이거나 원문·대체어 중 하나가 빈칸인 행은 무시합니다. pdf_redactor 규칙 파일을 복사해 써도 됩니다."])
    for col, w in zip("ABCD", (30, 20, 8, 50)):
        ws.column_dimensions[col].width = w
    wb.save(path)


def load_name_pairs(path):
    """[(대체어, 원문)] — 긴 대체어부터 바꿔 부분 겹침 방지"""
    if not os.path.exists(path):
        return []
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb[NAME_SHEET] if NAME_SHEET in wb.sheetnames else wb.worksheets[0]
        pairs = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            row = list(row) + [None] * 3
            real, alias, use = (str(x).strip() if x is not None else "" for x in row[:3])
            if real and alias and real != alias and use.upper() != "N" and not real.startswith("※"):
                pairs.append((alias, real))
    finally:
        wb.close()
    return sorted(set(pairs), key=lambda x: -len(x[0]))


def restore_names(v, pairs):
    if isinstance(v, str):
        for alias, real in pairs:
            v = v.replace(alias, real)
    return v


def restore_names_in_workbook(wb, pairs):
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str):
                    nv = restore_names(c.value, pairs)
                    if nv != c.value:
                        c.value = nv


def _safe_name(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "_", str(s)).strip("_") or "company"


def _pdf_name(info):
    """기준정보의 PDF 파일명 — 확장자(.pdf)를 빼고 적어도 인식"""
    name = str(info.get("계리보고서 PDF 파일명") or "").strip()
    if name and not name.lower().endswith(".pdf"):
        name += ".pdf"
    return name


def _find_info_for_pdf(pdf_name):
    for p in glob.glob(os.path.join(INPUT_DIR, "actuarial_*_information_*.xlsx")):
        if os.path.basename(p).startswith("~$"):
            continue
        try:
            info, _ = read_info(p)
        except Exception:
            continue
        if _pdf_name(info) == pdf_name:
            return p
    return None


def main():
    ap = argparse.ArgumentParser(description="K-IFRS 1019 확정급여채무 계리보고서 검증앱")
    ap.add_argument("--file", help="input_data 안의 입력파일(actuarial_<회사>_information_fy<연도>.xlsx)")
    ap.add_argument("--pdf", help="input_data 안의 계리보고서 PDF — 입력파일이 없으면 자동 생성")
    ap.add_argument("--company", help="--pdf 로 새 입력파일을 만들 때 회사명(생략 시 보고서 표지 회사명)")
    ap.add_argument("--reparse", action="store_true", help="PDF를 다시 읽어 '보고서값' 시트를 덮어씀")
    ap.add_argument("--fiscal-month", type=int, default=None, help="결산월(기준정보 '결산월'이 비어 있을 때 사용, 기본 12)")
    ap.add_argument("--template", action="store_true", help="빈 입력 템플릿(actuarial_template.xlsx) 생성")
    args = ap.parse_args()

    os.makedirs(INPUT_DIR, exist_ok=True)
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    if args.template:
        path = os.path.join(INPUT_DIR, "actuarial_template.xlsx")
        if os.path.exists(path):
            os.remove(path)
        write_info_file(path, report_rows=[])
        print(f"템플릿 생성: {path}")
        return

    from report_parser import parse_report

    info_path = None
    parsed = None
    if args.pdf:
        pdf_name = os.path.basename(args.pdf)
        pdf_path = os.path.join(INPUT_DIR, pdf_name)
        if not os.path.exists(pdf_path):
            sys.exit(f"[오류] PDF 없음: {pdf_path}")
        info_path = _find_info_for_pdf(pdf_name)
        if info_path is None:
            print(f"PDF 읽는 중: {pdf_name}")
            parsed = parse_report(pdf_path)
            company = _safe_name(args.company or parsed["meta"].get("회사명(표지)") or os.path.splitext(pdf_name)[0])
            base = parsed["meta"].get("기준일")
            fy = base.year if base else date.today().year
            info_path = os.path.join(INPUT_DIR, f"actuarial_{company}_information_fy{fy}.xlsx")
            write_info_file(info_path, {"회사명": company, "계리보고서 PDF 파일명": pdf_name,
                                        "결산월": args.fiscal_month or 12}, flatten(parsed))
            print(f"입력파일 생성: {os.path.basename(info_path)} — '보고서값' 시트에 PDF 추출값 저장")
    elif args.file:
        info_path = os.path.join(INPUT_DIR, os.path.basename(args.file))
    else:
        cands = [p for p in glob.glob(os.path.join(INPUT_DIR, "actuarial_*_information_*.xlsx"))
                 if not os.path.basename(p).startswith("~$")]
        if len(cands) != 1:
            sys.exit("[오류] --file 또는 --pdf 를 지정하세요. 후보: " + ", ".join(os.path.basename(p) for p in cands))
        info_path = cands[0]
    if not os.path.exists(info_path):
        sys.exit(f"[오류] 입력파일 없음: {info_path}")

    info, rows = read_info(info_path)
    if args.fiscal_month and not info.get("결산월"):
        info["결산월"] = args.fiscal_month
    if parsed is None and (args.reparse or not rows):
        pdf_name = _pdf_name(info)
        pdf_path = os.path.join(INPUT_DIR, pdf_name)
        if not pdf_name or not os.path.exists(pdf_path):
            sys.exit("[오류] '보고서값' 시트가 비어 있고 '계리보고서 PDF 파일명'의 PDF를 찾을 수 없습니다.")
        print(f"PDF 읽는 중: {pdf_name}")
        parsed = parse_report(pdf_path)
        try:
            write_info_file(info_path, None, flatten(parsed))
            print("'보고서값' 시트 갱신 완료")
        except PermissionError:
            print("⚠ 입력파일이 열려 있어 '보고서값' 시트를 저장하지 못했습니다(검증은 계속 진행).")
        info, rows = read_info(info_path)
    data = unflatten(rows)
    if not data["meta"].get("기준일"):
        sys.exit("[오류] 보고서 기준일을 찾지 못했습니다 — '보고서값' 시트 메타/기준일을 입력하세요.")

    key = re.sub(r"^actuarial_|_information.*$", "", os.path.basename(info_path))
    company = _safe_name(info.get("회사명") or key)

    # 대체어 복원 파일 — 없으면 보고서 표지 회사명을 대체어로 채운 템플릿 생성
    npath = names_path(key)
    cover = str(data["meta"].get("회사명(표지)") or "").strip()
    if not os.path.exists(npath):
        create_names_template(npath, [cover] if cover else [])
        print(f"대체어 파일 생성: {os.path.basename(npath)} — 보고서의 바뀐 이름을 실제 이름으로 되돌리려면 '원문'을 채우세요.")
    name_pairs = load_name_pairs(npath)
    if name_pairs:
        print(f"대체어 복원 {len(name_pairs)}건 적용: " + ", ".join(f"{a}→{r}" for a, r in name_pairs))
        data["meta"]["회사명(표지)"] = restore_names(cover, name_pairs) or None
    # 결과 제목의 회사명: 기준정보 회사명 > 복원된 표지 회사명 > 파일명의 회사 키
    title_name = info.get("회사명") or (data["meta"]["회사명(표지)"] if cover and data["meta"]["회사명(표지)"] != cover else None) or key

    checks, period = run_checks(data, info)
    base = data["meta"]["기준일"]
    base_s = base.strftime("%Y%m%d") if hasattr(base, "strftime") else str(base)
    out = os.path.join(OUTPUT_DIR, f"actuarial_review_{company}_{base_s}.xlsx")
    try:
        write_output(out, title_name, data, checks, period, name_pairs)
    except PermissionError:
        sys.exit(f"[오류] 결과 파일이 엑셀에 열려 있어 저장하지 못했습니다 — 닫고 다시 실행하세요: {os.path.basename(out)}")

    cnt = {}
    for x in checks:
        cnt[x["verdict"]] = cnt.get(x["verdict"], 0) + 1
    print(f"검증 완료: {len(checks)}개 항목 — " + ", ".join(f"{k} {v}" for k, v in cnt.items()))
    for x in checks:
        if x["verdict"] in ("불일치", "추가검토"):
            print(f"  [{x['verdict']}] {x['plan']} {x['area']} {x['item']}  차이 {x['diff']}")
    print(f"결과 파일: {out}")


if __name__ == "__main__":
    main()
