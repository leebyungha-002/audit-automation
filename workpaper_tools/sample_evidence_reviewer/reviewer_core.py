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
_SHEET_NO_RE = re.compile(r"^(.+?)_(\d{1,3}(?:\.\d{1,3})*)(?=[._\s\-(\[]|$)")


def parse_sheet_no(path):
    m = _SHEET_NO_RE.match(Path(path).stem)
    if not m:
        return None, []
    return _plain(m.group(1)), [int(x) for x in m.group(2).split(".")]


def match_by_sheet_no(files, sheet, no):
    """'시트명_No' 규칙으로 이름 붙인 증빙 (회사가 샘플 목록 순번대로 증빙을 준 경우)."""
    try:
        no = int(float(no))
    except (TypeError, ValueError):
        return []
    aliases = sheet_aliases(sheet)
    hits = []
    for p in files:
        name, nums = parse_sheet_no(p)
        if name in aliases and no in nums:
            hits.append(p)
    return sorted(hits, key=lambda p: p.name)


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


def write_judgment(wb, sheet, info, excel_row, entry):
    """판정 1건을 결과 엑셀 해당 행에 기입. 서식은 건드리지 않고 값만 넣는다."""
    ws = wb[sheet]
    hr = info["header_row"]
    checks = [k for k in CHECK_ITEMS if entry.get("checks", {}).get(k)]
    result = entry.get("result", "")
    approval = "O" if entry.get("approval") else ""
    if info["mode"] == "15번":
        mark = {"적정": "O", "부적정": "X"}.get(result, result)
        note = entry.get("memo", "").strip()
        unchecked = [k.replace(" 일치", "") for k in CHECK_ITEMS if k not in checks]
        if result in ("부적정", "보류") and unchecked:
            note = f"[미확인·불일치: {', '.join(unchecked)}] {note}".strip()
        values = {"증빙종류": entry.get("evidence_type", ""), "증빙확인(O/X)": mark,
                  "승인확인(O/X)": approval, "예외사항": note, "확인자": entry.get("reviewer", "")}
    else:
        values = {"감사결과": result, "대사항목": ", ".join(checks), "감사메모": entry.get("memo", ""),
                  "증빙종류": entry.get("evidence_type", ""), "승인확인": approval,
                  "증빙파일": ", ".join(entry.get("files", [])), "확인자": entry.get("reviewer", "")}
    for name, val in values.items():
        c = _col_index(ws, hr, name)
        if c is None:   # 일반 목록: 오른쪽 끝에 열 추가 (머리글 서식은 마지막 머리글 칸을 따름)
            c = ws.max_column + 1
            ref = ws.cell(hr, len(info["headers"]))
            cell = ws.cell(hr, c, name)
            if ref.has_style:
                cell._style = ref._style
        ws.cell(excel_row, c).value = val if val != "" else None


def save_workbook(wb, out_xlsx):
    """저장 실패(엑셀에서 열려 있음 등) 시 오류 문구를 돌려준다."""
    try:
        wb.save(out_xlsx)
        return None
    except PermissionError:
        return f"결과 엑셀이 다른 프로그램(엑셀)에서 열려 있어 저장하지 못했습니다: {Path(out_xlsx).name} — 닫으면 다음 판정 때 함께 저장됩니다."
    except Exception as e:
        return f"결과 엑셀 저장 실패: {e}"
