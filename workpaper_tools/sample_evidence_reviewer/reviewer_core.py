"""감사 샘플 증빙 대사 — 화면(app.py)과 분리한 파일 처리 로직.

2026-12-02 C:/Users/USer/OneDrive/문서/Python_Program/Audit_Sample_test 의 Streamlit 앱을
옮겨 고침. 원래 앱의 문제와 고친 내용:
  - 증빙을 이미지(jpg/png 등)로만 찾음 → PDF(페이지 이미지 변환)·엑셀·CSV 증빙도 표시
  - 판정이 브라우저 세션에만 있어 새로고침하면 사라짐 → 판정마다 output/에 엑셀+JSON 자동 저장,
    다시 열면 이어서 검토
  - 파일명 '포함' 매칭이라 '_1'이 '_10' 파일에도 걸림 → 앞뒤가 영문·숫자가 아닐 때만 일치
  - 첫 시트만 읽고 서식이 사라진 새 파일로 저장 → 시트 선택, 원본 사본에 값만 기입(서식 유지)
  - journal_analyzer 15번(감사샘플링) 결과 파일을 그대로 열어 빈 증빙확인 칸을 채움
"""
import json
import re
import shutil
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment

BASE_DIR = Path(__file__).resolve().parent
ROOT = BASE_DIR.parent.parent
INPUT_DIR = BASE_DIR / "input"
OUTPUT_DIR = BASE_DIR / "output"
SETTINGS_FILE = BASE_DIR / "settings.json"

IMAGE_EXT = {".jpg", ".jpeg", ".png", ".gif", ".bmp", ".tif", ".tiff", ".webp"}
PDF_EXT = {".pdf"}
TABLE_EXT = {".xlsx", ".xlsm", ".xls", ".csv"}
EVIDENCE_EXT = IMAGE_EXT | PDF_EXT | TABLE_EXT

# 매칭 키 열 우선순위 (열 이름에 이 글자가 들어 있으면 해당)
KEY_PRIORITY = ("증빙번호", "샘플번호", "전표번호")
HEADER_HINTS = KEY_PRIORITY + ("전표일자", "거래처", "금액")

# journal_analyzer 15번 감사샘플링 결과의 빈 증빙확인 열
EVID15_COLS = ("증빙종류", "증빙확인(O/X)", "승인확인(O/X)", "예외사항", "확인자")
# 그 외 샘플 목록에는 끝에 이 열을 붙인다
GENERIC_COLS = ("감사결과", "대사항목", "감사메모", "증빙종류", "승인확인", "증빙파일", "확인자")
# 샘플 시트(판관비·운반비 등)에 직접 적는 증빙 내역 열 — 표 오른쪽에 덧붙인다
DETAIL_COLS = ("증빙파일", "확인한 항목", "미확인 항목", "증빙 메모")

CHECK_ITEMS = ("금액 일치", "일자 일치", "거래처명 일치", "적요/품명 일치")
RESULTS = ("적정", "부적정", "보류")
SKIP_SHEETS = ("실행정보", "샘플링조건")


# ── 설정(마지막 경로) ────────────────────────────────────────────────────────
def load_settings():
    try:
        return json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
    except Exception:
        return {}


def save_settings(**kw):
    s = load_settings()
    s.update(kw)
    SETTINGS_FILE.write_text(json.dumps(s, ensure_ascii=False, indent=2), encoding="utf-8")


# ── 샘플 목록 파일 후보 ────────────────────────────────────────────────────────
SAMPLING_PREFIX = "15_감사샘플링"


def _has_sampling_sheets(path):
    """통합 결과 파일에 15번 시트가 있는지 — workbook.xml만 읽어 빠르게 확인."""
    import zipfile
    try:
        with zipfile.ZipFile(path) as z:
            return SAMPLING_PREFIX in z.read("xl/workbook.xml").decode("utf-8", "ignore")
    except Exception:
        return False


def list_sample_files(company=None):
    """journal_analyzer/<회사>/results/ 의 15번 결과 + input/ 의 엑셀.

    15번만 따로 돌린 파일(15_감사샘플링_날짜.xlsx)과, 전체 실행한 통합 파일
    (분석결과_<회사>.xlsx) 중 15번 시트가 들어 있는 것 둘 다 표시한다.
    company(런처에서 선택)를 주면 그 회사 결과만 보여준다.
    """
    files = []
    ja = ROOT / "journal_analyzer"
    if ja.exists():
        co = company or "*"
        cands = [p for p in ja.glob(f"{co}/results/15_*.xlsx")]
        cands += [p for p in ja.glob(f"{co}/results/분석결과_*.xlsx") if _has_sampling_sheets(p)]
        files += sorted((p for p in cands if not p.name.startswith("~$")),
                        key=lambda p: (p.parent.parent.name, not p.name.startswith("분석결과"), p.name))
    if INPUT_DIR.exists():   # 증빙 엑셀이 섞여 있어도 샘플 목록 모양(번호 열 머리글)인 것만
        files += sorted(p for p in INPUT_DIR.glob("*.xls*")
                        if not p.name.startswith("~$") and _looks_like_sample_list(p))
    return files


def _looks_like_sample_list(path):
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
        try:
            for ws in wb.worksheets[:5]:
                for row in ws.iter_rows(max_row=15, values_only=True):
                    if any(any(k in _norm(v) for k in KEY_PRIORITY) for v in row if v is not None):
                        return True
        finally:
            wb.close()
    except Exception:
        pass
    return False


def file_label(p: Path):
    p = Path(p)
    try:
        rel = p.relative_to(ROOT)
        if rel.parts[0] == "journal_analyzer":
            return f"[{rel.parts[1]}] {p.name}"
    except ValueError:
        pass
    try:
        p.relative_to(INPUT_DIR)
        return f"[input] {p.name}"
    except ValueError:
        return str(p)


def output_paths(src: Path):
    """원본 → 결과 엑셀·진행 JSON 경로. 15번 결과는 회사명을 앞에 붙여 겹치지 않게."""
    src = Path(src)
    prefix = ""
    try:
        rel = src.relative_to(ROOT)
        if rel.parts[0] == "journal_analyzer":
            prefix = rel.parts[1] + "_"
    except ValueError:
        pass
    stem = f"{prefix}{src.stem}_검토결과"
    return OUTPUT_DIR / f"{stem}{src.suffix if src.suffix == '.xlsx' else '.xlsx'}", OUTPUT_DIR / f"{stem}.json"


# ── 시트 읽기 ────────────────────────────────────────────────────────────────
def _norm(v):
    """셀 값 → 표시·매칭용 문자열 (2026070720.0 → '2026070720')."""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d") if v.hour == v.minute == v.second == 0 else v.strftime("%Y-%m-%d %H:%M")
    return str(v).strip()


def review_sheets(wb):
    names = wb.sheetnames
    if any(s.startswith(SAMPLING_PREFIX) for s in names):   # 통합 결과 파일: 15번 시트만
        names = [s for s in names if s.startswith(SAMPLING_PREFIX)]
    return [s for s in names if not any(k in s for k in SKIP_SHEETS)] or list(names)


def read_sheet(ws):
    """표 머리글 행을 찾아 샘플 행 목록을 돌려준다.

    15번 결과처럼 위에 '회사명:' 같은 제목 줄이 있고 오른쪽에 빈 열을 두고 보조표가 붙어 있어도,
    머리글 행부터 첫 빈 머리글 칸 직전까지만 본 표로 읽는다.
    """
    header_row = 1
    for r, row in enumerate(ws.iter_rows(min_row=1, max_row=min(ws.max_row, 15), values_only=True), 1):
        texts = [_norm(v) for v in row]
        if any(any(h in t for h in HEADER_HINTS) for t in texts if t):
            header_row = r
            break
    headers = []
    for c in range(1, ws.max_column + 1):
        v = _norm(ws.cell(header_row, c).value)
        if not v:
            break
        headers.append(v)
    rows = []
    for r in range(header_row + 1, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, len(headers) + 1)]
        if all(v is None or str(v).strip() == "" for v in vals):
            break
        rows.append({"excel_row": r, "values": dict(zip(headers, vals))})
    mode = "15번" if all(c in headers for c in EVID15_COLS) else "일반"
    return {"header_row": header_row, "headers": headers, "rows": rows, "mode": mode}


def default_key_col(headers):
    for k in KEY_PRIORITY:
        for h in headers:
            if k in h:
                return h
    for h in headers:
        if "번호" in h and h != "No":
            return h
    return headers[0] if headers else None


# ── 증빙 파일 찾기 ────────────────────────────────────────────────────────────
def scan_evidence(folder):
    """폴더(하위 포함)의 증빙 파일 목록."""
    folder = Path(folder)
    if not folder.is_dir():
        return []
    return sorted(p for p in folder.rglob("*")
                  if p.is_file() and p.suffix.lower() in EVIDENCE_EXT and not p.name.startswith("~$"))


def match_evidence(files, key):
    """파일명에 key가 '독립된 덩어리'로 들어 있는 파일.

    앞뒤 글자가 영문·숫자면 다른 번호로 본다 → '기타매출_1'은 '기타매출_10.pdf'에 걸리지 않음.
    파일명이 key와 정확히 같은 파일을 맨 앞에 둔다.
    """
    key = _norm(key)
    if not key:
        return []
    pat = re.compile(r"(?<![0-9A-Za-z])" + re.escape(key) + r"(?![0-9A-Za-z])", re.IGNORECASE)
    hits = [p for p in files if pat.search(p.name)]
    return sorted(hits, key=lambda p: (p.stem.lower() != key.lower(), p.name))


def _plain(s):
    return re.sub(r"\s+", "", str(s)).lower()


def sheet_aliases(sheet):
    """시트명 → 증빙 파일명 앞부분으로 쓰일 수 있는 이름들.

    '15_감사샘플링_운반비(도)_차' → {'운반비(도)', '운반비', '운반비(도)_차', ...}
    (분석 접두어·방향(_차/_대/_양)·괄호 구분을 뗀 형태까지)
    """
    base = sheet[len(SAMPLING_PREFIX) + 1:] if sheet.startswith(SAMPLING_PREFIX + "_") else sheet
    names = {base}
    nodir = re.sub(r"_(차|대|양)$", "", base)
    names.add(nodir)
    for n in list(names):
        names.add(re.sub(r"\([^)]*\)", "", n))
    return {_plain(n) for n in names if n}


# 파일명 앞부분 '<이름>_<번호>[.<번호>...]' — 번호는 3자리까지(뒤에 붙는 날짜 20260710과 구분).
# '판관비_7.8.20260704_태웅로직스.pdf' → ('판관비', [7, 8])
# '~'는 범위: '판관비_1~5_증빙모음.pdf' → No 1~5 ('1-2'는 'No 1의 두 번째 파일'일 수 있어 범위로 보지 않음)
_SHEET_NO_RE = re.compile(r"^(.+?)_(\d{1,3}(?:[.~]\d{1,3})*)(?=[._\s\-(\[]|$)")


# 번호가 앞에 오는 형식 '[(머리말)] <번호>. <이름>_<거래처>_<일자>'
# '(케이산업 중간감사) 1. 판관비_이마트_20260121.pdf' → ('판관비', [1])
_NO_SHEET_RE = re.compile(r"^(?:\([^)]*\)\s*)?(\d{1,3}(?:[.~]\d{1,3})*)\.\s*([^\d\s_][^_]*)_")
_TAIL_DATE_RE = re.compile(r"_(20\d{6})$")


def parse_sheet_no(path):
    stem = Path(path).stem
    m = _NO_SHEET_RE.match(stem)
    if m:
        no_part, name = m.groups()
    else:
        m = _SHEET_NO_RE.match(stem)
        if not m:
            return None, []
        name, no_part = m.groups()
    nums = []
    for part in no_part.split("."):
        ends = [int(x) for x in part.split("~")]
        nums += range(min(ends), max(ends) + 1)
    return _plain(name), nums


def match_by_sheet_no(files, sheet, no, date=None):
    """'시트명_No' 또는 'No. 시트명_거래처_일자' 규칙으로 이름 붙인 증빙 (샘플 목록 순번대로 받은 경우).

    뒤 형식은 파일명 끝 일자가 전표일자(date)와 다르면 연결하지 않는다 — 다른 샘플 목록을
    골랐을 때 번호만 같은 엉뚱한 증빙이 붙는 것을 막는다. 여러 No를 묶은 파일은 일자를 보지 않는다.
    """
    try:
        no = int(float(no))
    except (TypeError, ValueError):
        return []
    aliases = sheet_aliases(sheet)
    day = re.sub(r"\D", "", _norm(date))[:8]
    hits = []
    for p in files:
        name, nums = parse_sheet_no(p)
        if name in aliases and no in nums:
            tail = _TAIL_DATE_RE.search(p.stem) if _NO_SHEET_RE.match(p.stem) and len(nums) == 1 else None
            if tail and len(day) == 8 and tail.group(1) != day:
                continue
            hits.append(p)
    return sorted(hits, key=lambda p: p.name)


def load_sample_sheets(path):
    """샘플 목록의 검토 시트만 빠르게 읽는다(파일 비교용) → {시트: read_sheet 결과}.

    통합 분석결과는 전체를 열면 10초 안팎 걸려, 읽기 전용으로 15번 시트 값만 옮겨 읽는다.
    """
    src = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        tmp = openpyxl.Workbook()
        out = {}
        for s in review_sheets(src):
            ws = tmp.create_sheet()
            for r, row in enumerate(src[s].iter_rows(values_only=True), 1):
                for col, v in enumerate(row, 1):
                    if v is not None:
                        ws.cell(r, col).value = v
            out[s] = read_sheet(ws)
        return out
    finally:
        src.close()


def count_matches(files, sheets):
    """샘플 목록 전체에서 증빙이 자동 연결되는 샘플 수 (매칭 기준 열 → '시트명_No' 순)."""
    n = 0
    for s, info in sheets.items():
        key_col = default_key_col(info["headers"])
        for r in info["rows"]:
            v = r["values"]
            if match_evidence(files, v.get(key_col)) or match_by_sheet_no(files, s, v.get("No"), v.get("전표일자")):
                n += 1
    return n


def rank_sample_files(stats, company):
    """{파일: {'samples','matched','mtime'}} → 추천 순서.

    증빙이 많이 연결되는 파일 → 그 회사 결과(input/ 보다 우선) → 샘플이 많은 파일 → 최신 파일.
    연결되는 증빙이 없으면 샘플 수는 의미가 없으므로 최신 파일을 앞에 둔다.
    """
    def key(p):
        s = stats[p]
        return (s["matched"], p.parent.parent.name == company, s["samples"] if s["matched"] else 0, s["mtime"])
    return sorted(stats, key=key, reverse=True)


def has_judgments(sample_path):
    prog = load_progress(output_paths(sample_path)[1])
    return any(v for k, v in prog.items() if not k.startswith("_"))


# ── 진행 상태 저장/복구 ───────────────────────────────────────────────────────
def load_progress(json_path):
    try:
        return json.loads(Path(json_path).read_text(encoding="utf-8"))
    except Exception:
        return {}


def save_progress(json_path, progress):
    Path(json_path).parent.mkdir(parents=True, exist_ok=True)
    tmp = Path(json_path).with_suffix(".tmp")
    tmp.write_text(json.dumps(progress, ensure_ascii=False, indent=1), encoding="utf-8")
    tmp.replace(json_path)


def prepare_output(src, out_xlsx, out_json, keep_sheets):
    """결과 엑셀·진행 상태를 준비한다 → (workbook, progress, 안내문구).

    - 결과 엑셀이 없으면 원본을 복사해 만든다 (원본은 절대 수정하지 않음). 통합 결과 파일
      (분석결과_<회사>.xlsx)이면 검토할 15번 시트와 실행정보만 남겨 저장이 느려지지 않게 한다.
    - 분석결과_<회사>.xlsx는 전체 재실행 때 같은 이름으로 덮어써지므로, 원본 수정시각이
      진행 기록과 다르면 샘플이 바뀐 것으로 보고 이전 검토결과를 '_이전_시각' 이름으로 옮긴 뒤 새로 시작.
    """
    src, out_xlsx, out_json = Path(src), Path(out_xlsx), Path(out_json)
    mtime = round(src.stat().st_mtime, 3)
    progress = load_progress(out_json)
    notice = None
    old = progress.get("_source_mtime")
    if old is not None and old != mtime:
        stamp = datetime.now().strftime("%Y%m%d_%H%M")
        for p in (out_xlsx, out_json):
            if p.exists():
                p.replace(p.with_name(f"{p.stem}_이전_{stamp}{p.suffix}"))
        notice = (f"원본 파일이 지난 검토 이후 다시 만들어졌습니다(샘플이 바뀌었을 수 있음). "
                  f"이전 검토결과는 output/ 에 '_이전_{stamp}' 이름으로 보관하고 새로 시작합니다.")
        progress = {}
    if not out_xlsx.exists():
        out_xlsx.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src, out_xlsx)
        wb = openpyxl.load_workbook(out_xlsx)
        extra = [s for s in wb.sheetnames if s not in keep_sheets and not any(k in s for k in SKIP_SHEETS)]
        if extra and len(extra) < len(wb.sheetnames):
            for s in extra:
                wb.remove(wb[s])
            wb.save(out_xlsx)
    else:
        wb = openpyxl.load_workbook(out_xlsx)
    progress["_source_mtime"] = mtime
    save_progress(out_json, progress)
    return wb, progress, notice


def _col_index(ws, header_row, name):
    for c in range(1, ws.max_column + 1):
        if _norm(ws.cell(header_row, c).value) == name:
            return c
    return None


# ── 증빙종류·필수증빙 규칙 (evidence_rules.xlsx) ──────────────────────────────
RULES_FILE = BASE_DIR / "evidence_rules.xlsx"
ETC_TYPE = "기타"

# (증빙종류, 확인항목, 자동인식 키워드) — 위에서부터 먼저 맞는 종류로 추정하므로
# '세금계산서'가 '계산서'보다, 'packing list'가 'invoice'보다 앞에 있어야 한다.
_DEFAULT_TYPES = [
    ("Packing List", "품명·수량(인보이스와 일치), 포장·중량", "packing list, packinglist, 포장명세서"),
    ("수출신고필증", "신고수리일·선적일 기간귀속, 신고금액·통화, 품목·수량, 수출자·구매자",
     "수출신고필증, 수출신고, 수출면장, export declaration, 면장"),
    ("B/L", "선적일(On board) 기간귀속, 송하인·수하인, 품명·수량",
     "bill of lading, b/l, 선하증권, air waybill, airway bill, awb"),
    ("Invoice", "거래처, 인보이스 일자, 금액·통화, 품명·수량", "commercial invoice, invoice, 인보이스"),
    ("세금계산서", "공급자·공급받는자, 작성일자, 공급가액·세액, 품목", "전자세금계산서, 세금계산서, tax invoice"),
    ("계산서", "공급자·공급받는자, 작성일자, 금액, 품목", "계산서"),
    ("계약서", "계약당사자, 계약금액·단가, 인도조건(Incoterms), 결제조건, 계약기간",
     "계약서, agreement, contract, 약정서"),
    ("거래명세서", "거래처, 일자, 품목·수량·금액", "거래명세서, 거래명세표"),
    ("신용카드전표", "가맹점, 일자, 금액, 업무관련성", "신용카드, 카드매출전표, 카드영수증, 매출전표"),
    ("현금영수증", "발행처, 일자, 금액, 업무관련성", "현금영수증"),
    ("입금·이체증", "일자, 금액, 상대방 계좌·명의", "입금증, 이체확인, 송금, remittance, 거래내역, 이체"),
    ("급여대장", "대상기간, 인원·금액, 원장금액 일치", "급여대장, 급여명세"),
    ("품의서", "승인권자 결재, 금액, 일자, 내용", "품의서, 지출결의, 결재"),
    ("영수증", "발행처, 일자, 금액, 업무관련성", "영수증, receipt, 고지서, 청구서"),
    (ETC_TYPE, "금액, 일자, 거래처, 내용", ""),
]
# (계정 키워드 — '+'는 모두 포함, 필수증빙 — 쉼표로 구분, '|'는 그중 하나)
_DEFAULT_REQUIRED = [
    ("해외+매출", "Invoice, 수출신고필증|B/L", "수출매출: 인보이스 + 선적 증빙(신고필증 또는 B/L)"),
    ("수출", "Invoice, 수출신고필증|B/L", ""),
    ("국내+매출", "세금계산서|계산서|거래명세서", ""),
    ("보증금", "계약서, 입금·이체증", ""),
    ("비품", "세금계산서|신용카드전표|영수증", ""),
    ("급여", "급여대장", ""),
]


def _split(s, sep=","):
    return [x.strip() for x in str(s or "").split(sep) if x.strip()]


def ensure_rules_file():
    if RULES_FILE.exists():
        return
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "증빙종류"
    ws.append(["증빙종류", "확인항목(쉼표 구분)", "자동인식 키워드(쉼표 구분, 위 행부터 먼저 적용)"])
    for r in _DEFAULT_TYPES:
        ws.append(list(r))
    ws2 = wb.create_sheet("필수증빙")
    ws2.append(["계정 키워드('+'는 모두 포함)", "필수증빙(쉼표 구분, '|'는 그중 하나)", "비고"])
    for r in _DEFAULT_REQUIRED:
        ws2.append(list(r))
    for w, widths in ((ws, (16, 60, 60)), (ws2, (24, 44, 44))):
        for i, width in enumerate(widths):
            w.column_dimensions["ABC"[i]].width = width
    wb.save(RULES_FILE)


def load_rules():
    """→ {'types': {종류: {'items': [...], 'keywords': [...]}}, 'required': [(키워드들, [[종류...], ...]), ...]}"""
    ensure_rules_file()
    types, required = {}, []
    try:
        wb = openpyxl.load_workbook(RULES_FILE, read_only=True, data_only=True)
        for row in wb["증빙종류"].iter_rows(min_row=2, values_only=True):
            if row and row[0]:
                types[str(row[0]).strip()] = {"items": _split(row[1] if len(row) > 1 else ""),
                                              "keywords": [k.lower() for k in _split(row[2] if len(row) > 2 else "")]}
        for row in wb["필수증빙"].iter_rows(min_row=2, values_only=True):
            if row and row[0] and len(row) > 1 and row[1]:
                required.append(([k.strip() for k in str(row[0]).split("+") if k.strip()],
                                 [_split(g, "|") for g in _split(row[1])]))
        wb.close()
    except Exception:
        types = {t: {"items": _split(i), "keywords": _split(k)} for t, i, k in _DEFAULT_TYPES}
    if ETC_TYPE not in types:
        types[ETC_TYPE] = {"items": ["금액", "일자", "거래처", "내용"], "keywords": []}
    return {"types": types, "required": required}


def guess_type(text, rules):
    t = re.sub(r"\s+", " ", str(text or "")).lower()
    if not t.strip():
        return ""
    for name, d in rules["types"].items():
        if any(k and k in t for k in d["keywords"]):
            return name
    return ""


def required_groups(account, rules):
    """계정명 → 필수 증빙 묶음 목록(각 묶음은 그중 하나면 충족). 맞는 규칙이 여러 개면 첫 규칙."""
    a = str(account or "")
    for kws, groups in rules["required"]:
        if kws and all(k in a for k in kws):
            return groups
    return []


def missing_required(groups, doc_types):
    have = set(doc_types)
    return [" 또는 ".join(g) for g in groups if not have.intersection(g)]


# ── 페이지 범위 ──────────────────────────────────────────────────────────────
def parse_pages(spec, n_pages):
    """'1-2, 4' → [1, 2, 4]. 빈칸·'전체' → 모든 페이지."""
    s = str(spec or "").strip()
    if not s or s in ("전체", "all"):
        return list(range(1, n_pages + 1))
    out = []
    for part in re.split(r"[,\s]+", s):
        m = re.fullmatch(r"(\d+)\s*[-~]\s*(\d+)", part)
        if m:
            a, b = sorted((int(m.group(1)), int(m.group(2))))
            out += range(a, b + 1)
        elif part.isdigit():
            out.append(int(part))
    return [p for p in dict.fromkeys(out) if 1 <= p <= max(n_pages, 1)]


def pages_label(pages, n_pages):
    """[1,2,3,5] → '1-3,5'. 문서 전체면 ''."""
    if not pages or (n_pages and pages == list(range(1, n_pages + 1))):
        return ""
    pages = sorted(set(pages))
    runs, start, prev = [], pages[0], pages[0]
    for p in pages[1:] + [None]:
        if p is not None and p == prev + 1:
            prev = p
            continue
        runs.append(f"{start}-{prev}" if start != prev else str(start))
        if p is not None:
            start = prev = p
    return ",".join(runs)


def group_pages(page_types):
    """페이지별 추정 종류 ['Invoice','', '수출신고필증','수출신고필증'] → 연속 구간 묶음.

    추정 못 한 페이지('')는 앞 문서에 붙인다(스캔본 2쪽째 등).
    """
    docs = []
    for i, t in enumerate(page_types, 1):
        if docs and (t == "" or t == docs[-1]["type"]):
            docs[-1]["pages"].append(i)
        else:
            docs.append({"type": t, "pages": [i]})
    return docs


# ── 여러 샘플을 묶은 PDF에서 이 샘플의 페이지 찾기 ─────────────────────────────
_CORP_RE = re.compile(r"주식회사|유한회사|\(주\)|\(유\)|㈜")
_DATE_RE = re.compile(r"(?<!\d)(20\d{2}|\d{2})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})(?!\d)|(?<!\d)(20\d{2})(\d{2})(\d{2})(?!\d)")


def _name_key(s):
    return re.sub(r"[^0-9a-z가-힣]", "", _CORP_RE.sub("", str(s or "").lower()))


def _dates(text):
    out = set()
    for m in _DATE_RE.finditer(text):
        y, mo, d = m.group(1, 2, 3) if m.group(1) else m.group(4, 5, 6)
        y, mo, d = int(y) + (2000 if len(y) == 2 else 0), int(mo), int(d)
        if 1 <= mo <= 12 and 1 <= d <= 31:
            out.add((y, mo, d))
    return out


def page_facts(texts):
    """페이지별 글자 → 대조용 {금액 집합, 일자 집합, 이름 비교용 글자, 원문}."""
    return [{"nums": {int(n.replace(",", "")) for n in re.findall(r"(?<![\d,.])\d{1,3}(?:,\d{3})+(?![\d,])|(?<![\d,.])\d{4,12}(?![\d,])", t)},
             "dates": _dates(t), "name": _name_key(t), "text": t} for t in texts]


def find_sample_pages(facts, values, used=()):
    """이 샘플의 증빙으로 보이는 페이지 → [{page, score, why}] (가장 많이 일치한 페이지들만, 쪽 순서).

    금액(또는 부가세 10% 포함 금액)이나 샘플번호·전표번호가 있거나, 거래처와 일자가 함께 있는 페이지만 후보.
    일치 정도가 같으면 다른 샘플에 이미 지정된 페이지(used)보다 아직 안 쓴 페이지를 고른다
    (매월 같은 금액이 반복되는 임차료·리스료 등).
    """
    amounts = set()
    for c in ("샘플금액", "차변", "대변", "금액"):
        try:
            a = abs(round(float(str(values.get(c) or 0).replace(",", ""))))
        except (ValueError, OverflowError):
            continue
        if a >= 1000:
            amounts.add(a)
    vat = {a + a // 10 for a in amounts} | {round(a * 1.1) for a in amounts}
    dates = _dates(_norm(values.get("전표일자")))
    vendor = _name_key(values.get("거래처명") or values.get("거래처"))
    ids = [_norm(values.get(c)) for c in ("증빙번호", "샘플번호", "전표번호")]
    id_pats = [re.compile(r"(?<![0-9A-Za-z])" + re.escape(i) + r"(?![0-9A-Za-z])", re.IGNORECASE) for i in ids if len(i) >= 4]
    hits = []
    for pg, f in enumerate(facts, 1):
        why, score = [], 0
        by_id = any(p.search(f["text"]) for p in id_pats)
        by_amt = bool(f["nums"] & amounts)
        by_vat = not by_amt and bool(f["nums"] & vat)
        by_vendor = len(vendor) >= 2 and vendor in f["name"]
        by_date = bool(f["dates"] & dates)
        for ok, pt, label in ((by_id, 6, "샘플·전표번호"), (by_amt, 4, "금액"), (by_vat, 3, "부가세 포함 금액"),
                              (by_vendor, 2, "거래처"), (by_date, 2, "일자")):
            if ok:
                score += pt
                why.append(label)
        if by_id or by_amt or by_vat or (by_vendor and by_date):
            hits.append({"page": pg, "score": score, "why": why})
    if not hits:
        return []
    best = max(h["score"] for h in hits)
    hits = [h for h in hits if h["score"] == best]
    return [h for h in hits if h["page"] not in used] or hits


def autofill_pages(hits):
    """구분표에 자동으로 채울 후보. 거래처·일자만 맞는 페이지가 여럿이면 다른 샘플 증빙일 수 있어 채우지 않는다."""
    strong = any(w in h["why"] for h in hits for w in ("샘플·전표번호", "금액", "부가세 포함 금액"))
    return [h["page"] for h in hits] if strong or len(hits) == 1 else []


def used_pages(progress, file, n_pages, skip):
    """같은 파일에서 다른 샘플에 이미 지정한 페이지 → {페이지: [샘플]}. skip=(시트, 엑셀행)은 현재 샘플."""
    out = {}
    for s, entries in progress.items():
        if not isinstance(entries, dict):
            continue
        for erow, e in entries.items():
            if (s, erow) == skip:
                continue
            for d in e.get("docs") or []:
                if d.get("file") == file:
                    for p in parse_pages(d.get("pages"), n_pages):
                        name = e.get("key") or f"No {e.get('no')}"
                        if name not in out.setdefault(p, []):
                            out[p].append(name)
    return out


def candidate_docs(pages, texts, rules):
    """후보 페이지 → 증빙 구분표 초기값. 이어진 페이지이고 종류가 같거나 추정 못 하면 한 줄로 묶는다."""
    docs = []
    for p in pages:
        t = guess_type(texts[p - 1], rules)
        if docs and p == docs[-1]["pages"][-1] + 1 and t in ("", docs[-1]["type"]):
            docs[-1]["pages"].append(p)
        else:
            docs.append({"type": t, "pages": [p]})
    return docs


def doc_summary(doc, n_pages=None):
    pl = doc.get("pages", "")
    return f"{doc.get('type') or ETC_TYPE}{' p.' + pl if pl else ''}"


# ── 결과 기입 ────────────────────────────────────────────────────────────────
def exception_note(entry):
    """예외사항 문구: 필수증빙 누락은 항상, 미확인 항목은 부적정·보류일 때만 앞에 붙인다."""
    note = entry.get("memo", "").strip()
    parts = []
    if entry.get("missing"):
        parts.append(f"[증빙누락: {', '.join(entry['missing'])}]")
    if entry.get("result") in ("부적정", "보류"):
        unchecked = [f"{d.get('type') or ETC_TYPE}({', '.join(d['unchecked'])})"
                     for d in entry.get("docs", []) if d.get("unchecked")]
        if unchecked:
            parts.append(f"[미확인: {'; '.join(unchecked)}]")
    return " ".join(parts + ([note] if note else []))


def entry_docs(entry):
    """판정의 증빙 묶음 목록. 증빙별 확인표 이전(2026-12-02) 형식(files·checks)도 같은 모양으로 바꾼다."""
    if entry.get("docs"):
        return entry["docs"]
    checks = entry.get("checks") or {}
    return [{"file": f, "pages": "", "type": entry.get("evidence_type", ""),
             "checked": [k for k, v in checks.items() if v], "unchecked": [k for k, v in checks.items() if not v],
             "note": ""} for f in entry.get("files") or []]


def detail_values(docs):
    """증빙 묶음 → 샘플 시트에 적을 문구. 증빙이 여러 개면 번호를 붙여 줄을 나눈다."""
    def lines(texts):
        if len(texts) <= 1:
            return texts[0] if texts else ""
        return "\n".join(f"{i}) {t}" for i, t in enumerate(texts, 1) if t)
    return {
        "증빙파일": lines([re.split(r"[\\/]", d.get("file", ""))[-1] + (f" (p.{d['pages']})" if d.get("pages") else "")
                       for d in docs]),
        "확인한 항목": lines([", ".join(d.get("checked", [])) for d in docs]),
        "미확인 항목": lines([", ".join(d.get("unchecked", [])) for d in docs]),
        "증빙 메모": lines([d.get("note", "") for d in docs]),
    }


def write_judgment(wb, sheet, info, excel_row, entry):
    """판정 1건을 결과 엑셀 해당 행에 기입. 서식은 건드리지 않고 값만 넣는다."""
    ws = wb[sheet]
    hr = info["header_row"]
    result = entry.get("result", "")
    approval = "O" if entry.get("approval") else ""
    docs = entry_docs(entry)
    types_txt = ", ".join(doc_summary(d) for d in docs)
    if info["mode"] == "15번":
        mark = {"적정": "O", "부적정": "X"}.get(result, result)
        values = {"증빙종류": types_txt, "증빙확인(O/X)": mark,
                  "승인확인(O/X)": approval, "예외사항": exception_note(entry), "확인자": entry.get("reviewer", "")}
    else:
        checked = "; ".join(f"{d.get('type') or ETC_TYPE}: {', '.join(d['checked'])}"
                            for d in docs if d.get("checked"))
        values = {"감사결과": result, "대사항목": checked, "감사메모": exception_note(entry),
                  "증빙종류": types_txt, "승인확인": approval, "확인자": entry.get("reviewer", "")}
    values.update(detail_values(docs))
    for name, val in values.items():
        c = _col_index(ws, hr, name)
        if c is None:   # 오른쪽 끝에 열 추가 (머리글 서식은 마지막 머리글 칸을 따름)
            c = ws.max_column + 1
            if name == DETAIL_COLS[0] and ws.max_column > len(info["headers"]) and info["mode"] == "15번":
                c += 1   # 오른쪽 보조표가 있는 시트는 한 칸 띄워 그 뒤에
            ref = ws.cell(hr, len(info["headers"]))
            cell = ws.cell(hr, c, name)
            if ref.has_style:
                cell._style = ref._style
            if name in DETAIL_COLS:
                ws.column_dimensions[openpyxl.utils.get_column_letter(c)].width = 40 if name != "미확인 항목" else 30
        cell = ws.cell(excel_row, c)
        cell.value = val if val != "" else None
        if name in DETAIL_COLS:
            cell.alignment = Alignment(wrap_text=True, vertical="top")


def rewrite_all(wb, progress, sheets, with_doc_sheet=False):
    """저장된 판정 전체를 결과 엑셀에 다시 기입한다 (예전 형식 결과에 증빙 내역 열을 채울 때도 사용)."""
    for sheet, info in sheets.items():
        for erow, entry in progress.get(sheet, {}).items():
            write_judgment(wb, sheet, info, int(erow), entry)
    update_doc_sheet(wb, progress, list(sheets), with_doc_sheet)


# ── 같은 회사의 다른 검토결과에서 판정 가져오기 ───────────────────────────────
_ID_COLS = ("전표일자", "전표번호", "계정명", "거래처명", "적요", "차변", "대변", "샘플금액")


def _sample_ids(info):
    """샘플 행 → 식별값. 같은 내용의 행이 둘 이상이면 No까지 붙여 구분한다."""
    ids = {str(r["excel_row"]): tuple(_norm(r["values"].get(c)) for c in _ID_COLS) for r in info["rows"]}
    nos = {str(r["excel_row"]): _norm(r["values"].get("No")) for r in info["rows"]}
    vals = list(ids.values())
    return {k: (v if vals.count(v) == 1 else v + (nos[k],)) for k, v in ids.items() if v[1]}   # 전표번호 없으면 제외


def find_importable(src, out_json, progress, sheets):
    """같은 회사의 다른 검토결과(통합 파일·15번 단독 파일·_이전_ 보관본)에서 아직 판정하지 않은 같은 샘플의 판정.

    시트명과 전표 내용(일자·번호·계정·거래처·적요·금액)이 모두 같은 행만 대상. → {시트: {엑셀행: 판정}}
    같은 샘플이 여러 결과에 있으면 판정시각이 가장 늦은 것을 쓴다.
    """
    src, out_json = Path(src), Path(out_json)
    try:
        rel = src.relative_to(ROOT)
    except ValueError:
        return {}
    if rel.parts[0] != "journal_analyzer":
        return {}
    todo = {}
    for s, info in sheets.items():
        ids = {v: k for k, v in _sample_ids(info).items() if k not in progress.get(s, {})}
        if ids:
            todo[s] = ids
    found = {}
    co = rel.parts[1]
    for js in sorted(out_json.parent.glob("*.json")):
        xl = js.with_name(js.stem + ".xlsx")
        if js == out_json or not js.name.startswith((f"{co}_15_", f"{co}_분석결과_")) or not xl.exists():
            continue
        other = load_progress(js)
        if not any(other.get(s) for s in todo):
            continue
        try:
            wb = openpyxl.load_workbook(xl, data_only=True)
        except Exception:
            continue
        for s, ids in todo.items():
            if not other.get(s) or s not in wb.sheetnames:
                continue
            for erow, sid in _sample_ids(read_sheet(wb[s])).items():
                e = other[s].get(erow)
                if not e or sid not in ids:
                    continue
                cur = found.setdefault(s, {}).get(ids[sid])
                if cur is None or e.get("time", "") > cur.get("time", ""):
                    found[s][ids[sid]] = {**e, "imported_from": js.name}
        wb.close()
    return {s: v for s, v in found.items() if v}


DOC_SHEET = "증빙별확인"
_DOC_HEADERS = ["시트", "No", "샘플", "계정", "판정", "증빙파일", "페이지", "증빙종류",
                "확인한 항목", "미확인 항목", "증빙 메모", "필수증빙 누락", "확인자", "판정시각"]


def update_doc_sheet(wb, progress, sheet_order, enabled):
    """'증빙별확인' 시트는 선택했을 때만 만든다. 끄면 결과 엑셀에서 뺀다(내용은 샘플 시트와 .json에 있음)."""
    if enabled:
        write_doc_sheet(wb, progress, sheet_order)
    elif DOC_SHEET in wb.sheetnames:
        wb.remove(wb[DOC_SHEET])


def write_doc_sheet(wb, progress, sheet_order):
    """판정한 샘플의 증빙 묶음을 한 줄씩 '증빙별확인' 시트에 다시 쓴다 (조서 근거용)."""
    from openpyxl.styles import Font, PatternFill
    if DOC_SHEET in wb.sheetnames:
        wb.remove(wb[DOC_SHEET])
    ws = wb.create_sheet(DOC_SHEET)
    ws.append(_DOC_HEADERS)
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DDEBF7")
    for sheet in sheet_order:
        entries = progress.get(sheet, {})
        for erow in sorted(entries, key=lambda k: int(k)):
            e = entries[erow]
            docs = entry_docs(e) or [{}]
            for d in docs:
                ws.append([sheet.replace(SAMPLING_PREFIX + "_", ""), e.get("no"), e.get("key"), e.get("account"),
                           e.get("result"), d.get("file"), d.get("pages") or "전체", d.get("type"),
                           ", ".join(d.get("checked", [])), ", ".join(d.get("unchecked", [])), d.get("note"),
                           ", ".join(e.get("missing", [])), e.get("reviewer"), e.get("time")])
    for i, w in enumerate((18, 5, 20, 16, 7, 36, 8, 14, 40, 30, 30, 20, 8, 16), 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws.freeze_panes = "A2"


def save_workbook(wb, out_xlsx):
    """저장 실패(엑셀에서 열려 있음 등) 시 오류 문구를 돌려준다."""
    try:
        wb.save(out_xlsx)
        return None
    except PermissionError:
        return f"결과 엑셀이 다른 프로그램(엑셀)에서 열려 있어 저장하지 못했습니다: {Path(out_xlsx).name} — 닫으면 다음 판정 때 함께 저장됩니다."
    except Exception as e:
        return f"결과 엑셀 저장 실패: {e}"
