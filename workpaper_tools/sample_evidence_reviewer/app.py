"""감사 샘플 증빙 대사 앱 (Streamlit).

실행: run_app.bat 또는 런처 [증빙 대사] → 브라우저에서 열림.
샘플 목록(input/ 엑셀 또는 journal_analyzer 15번 감사샘플링 결과)과 증빙 폴더를 고르면
샘플마다 전표 정보와 증빙(이미지·PDF·엑셀)을 나란히 보여주고, 증빙 묶음(파일·페이지별
Invoice/수출신고필증/계약서 등)마다 확인 항목을 체크하게 한다. 판정할 때마다
output/<원본명>_검토결과.xlsx(+ 진행 .json)에 자동 저장한다.
"""
import sys
from pathlib import Path

import pandas as pd
import streamlit as st

sys.path.insert(0, str(Path(__file__).resolve().parent))
import ocr  # noqa: E402
import reviewer_core as core  # noqa: E402

st.set_page_config(page_title="감사 샘플 증빙 대사", page_icon="📋", layout="wide")

st.markdown("""
<style>
.key-box {font-weight:700;font-size:1.2rem;color:#0b5394;padding:.6rem .9rem;background:#e7f1fb;
          border-left:4px solid #0b5394;border-radius:6px;margin-bottom:.8rem;}
.badge {display:inline-block;padding:.15rem .6rem;border-radius:4px;font-weight:600;}
.b-적정 {background:#d4edda;color:#155724;} .b-부적정 {background:#f8d7da;color:#721c24;}
.b-보류 {background:#fff3cd;color:#856404;}
</style>
""", unsafe_allow_html=True)

ss = st.session_state


# ── 증빙 표시 ────────────────────────────────────────────────────────────────
@st.cache_data(show_spinner=False, max_entries=64)
def pdf_page_count(path, mtime):
    import pymupdf
    with pymupdf.open(path) as doc:
        return doc.page_count


@st.cache_data(show_spinner=False, max_entries=512)
def pdf_page_png(path, mtime, page, dpi):
    import pymupdf
    with pymupdf.open(path) as doc:
        return doc[page].get_pixmap(dpi=dpi).tobytes("png")


@st.cache_data(show_spinner=False, max_entries=64)
def pdf_page_texts(path, mtime):
    import pymupdf
    with pymupdf.open(path) as doc:
        return [p.get_text() for p in doc]


@st.cache_data(show_spinner=False, max_entries=32)
def read_table(path, mtime):
    p = Path(path)
    if p.suffix.lower() == ".csv":
        for enc in ("utf-8-sig", "cp949"):
            try:
                return {"CSV": pd.read_csv(p, encoding=enc, header=None, dtype=str)}
            except UnicodeDecodeError:
                continue
    return pd.read_excel(p, sheet_name=None, header=None, dtype=str)


@st.cache_resource(show_spinner=False)
def ocr_available():
    return ocr.available()


def bundle_texts(path, mtime, use_ocr):
    """묶음 PDF의 페이지별 글자 → (글자, 인식 실패 쪽). 스캔 페이지는 윈도우 글자 인식으로 채운다."""
    texts = pdf_page_texts(path, mtime)
    if not use_ocr or all(t.strip() for t in texts):
        return texts, []
    memo = ss.setdefault("ocr_texts", {})
    if (path, mtime) not in memo:
        bar = st.progress(0.0, text="스캔 페이지 글자를 읽는 중입니다(처음 한 번만)…")
        memo[(path, mtime)] = ocr.fill_texts(
            path, texts, core.OUTPUT_DIR / "ocr_cache",
            lambda n, total: bar.progress(n / total, text=f"스캔 페이지 글자를 읽는 중입니다(처음 한 번만)… {n}/{total}쪽"))
        bar.empty()
    return memo[(path, mtime)]


def file_info(path: Path, rules):
    """→ (페이지 수, 자동 추정 문서 구간 목록, 글자 있는 페이지 수)."""
    ext = path.suffix.lower()
    by_name = core.guess_type(path.stem.replace("_", " "), rules)
    if ext in core.PDF_EXT:
        mtime = path.stat().st_mtime
        n = pdf_page_count(str(path), mtime)
        texts = pdf_page_texts(str(path), mtime)
        guesses = [core.guess_type(t, rules) for t in texts]
        docs = core.group_pages(guesses)
        if docs and docs[0]["type"] == "":
            docs[0]["type"] = by_name
        return n, docs, sum(1 for t in texts if t.strip())
    return 1, [{"type": by_name, "pages": [1]}], 0


def show_file(path: Path, key, n_pages, focus=None, marks=None):
    """썸네일 + 크게 보기(여러 쪽 고르면 나란히).

    focus: 묶음 PDF에서 이 샘플의 후보 페이지(처음에 크게 보여줌), marks: {페이지: 썸네일 설명}.
    """
    marks = marks or {}
    ext = path.suffix.lower()
    mtime = path.stat().st_mtime
    try:
        if ext in core.IMAGE_EXT:
            st.image(str(path), width="stretch")
        elif ext in core.PDF_EXT:
            if n_pages > 1:
                per = 8
                thumbs = list(range(n_pages))
                if focus and n_pages > 16 and not st.checkbox(f"전체 {n_pages}쪽 썸네일 보기", key=f"all_{key}",
                                                              help="끄면 후보 페이지와 그 앞뒤 2쪽만 보여줍니다."):
                    thumbs = [pg for pg in thumbs if any(abs(pg + 1 - f) <= 2 for f in focus)]
                for start in range(0, len(thumbs), per):
                    cols = st.columns(per)
                    for j, pg in enumerate(thumbs[start:start + per]):
                        cols[j].image(pdf_page_png(str(path), mtime, pg, 30),
                                      caption=f"p.{pg + 1}{marks.get(pg + 1, '')}", width="stretch")
                big = st.multiselect("크게 볼 페이지 (2~3개 고르면 나란히 비교)", list(range(1, n_pages + 1)),
                                     default=(focus or [1])[:3], max_selections=3, key=f"big_{key}")
            else:
                big = [1]
            if big:
                cols = st.columns(len(big))
                for c, pg in zip(cols, big):
                    c.image(pdf_page_png(str(path), mtime, pg - 1, 150 if len(big) == 1 else 120),
                            caption=f"p.{pg}", width="stretch")
        else:
            sheets_ = read_table(str(path), mtime)
            names = list(sheets_)
            tabs = st.tabs(names) if len(names) > 1 else [st.container()]
            for t, n in zip(tabs, names):
                with t:
                    st.dataframe(sheets_[n].fillna(""), height=480)
        with open(path, "rb") as f:
            st.download_button("원본 파일 열기(다운로드)", f.read(), file_name=path.name, key=f"dl_{key}")
    except Exception as e:
        st.error(f"증빙을 표시하지 못했습니다: {e}")


@st.cache_data(show_spinner=False, max_entries=64)
def sample_sheets(path, mtime):
    return core.load_sample_sheets(path)


@st.cache_data(show_spinner=False, max_entries=256)
def sample_stats(path, mtime, ev_paths):
    """샘플 목록 파일의 (샘플 수, 증빙 연결 수). 읽을 수 없으면 (0, 0)."""
    try:
        sh = sample_sheets(path, mtime)
    except Exception:
        return 0, 0
    return sum(len(i["rows"]) for i in sh.values()), core.count_matches([Path(p) for p in ev_paths], sh)


# ── 런처에서 고른 회사 (streamlit run app.py -- --company <회사>) ───────────
def _arg_company():
    a = sys.argv[1:]
    if "--company" in a and a.index("--company") + 1 < len(a):
        return a[a.index("--company") + 1].strip() or None
    return None


company = _arg_company()
sfx = f"__{company}" if company else ""   # 마지막 파일·증빙 폴더는 회사별로 기억

# ── 사이드바: 파일·폴더 선택 ────────────────────────────────────────────────
settings = core.load_settings()
with st.sidebar:
    st.title("📋 감사 샘플 증빙 대사")
    if company:
        st.markdown(f"**회사: {company}**")

    ev_folder = st.text_input("증빙 폴더 경로 (하위 폴더 포함)", value=settings.get("evidence_folder" + sfx, ""))
    ev_folder = ev_folder.strip().strip('"')
    ev_files = core.scan_evidence(ev_folder) if ev_folder else []

    MANUAL = "(직접 경로 입력)"
    files = core.list_sample_files(company)
    last = settings.get("sample_file" + sfx, "")
    if company and not any(p.parent.parent.name == company for p in files):
        st.warning(f"{company}의 15번 감사샘플링 결과가 없습니다. journal_analyzer에서 15번을 먼저 실행하거나 직접 경로를 입력하세요.")

    stats, best = {}, None
    if company and files:   # 회사를 고르지 않으면 전체 회사 파일이라 비교하지 않는다
        with st.spinner("샘플 목록 비교 중..."):
            for p in files:
                mt = p.stat().st_mtime
                n_s, n_m = sample_stats(str(p), mt, tuple(str(e) for e in ev_files))
                stats[p] = {"samples": n_s, "matched": n_m, "mtime": mt}
        files = core.rank_sample_files(stats, company)
        best = files[0]

    # 선택 유지 순서: 이번에 직접 고른 파일 → 마지막에 연 파일(판정이 있거나 직접 입력한 경로) → 추천 파일
    current = ss.get("picked")
    if current != MANUAL and current not in files:
        lp = Path(last) if last else None
        if lp and lp not in files and lp.exists():
            current = MANUAL
        elif lp in files and (not company or core.has_judgments(lp)):
            current = lp
        else:
            current = best or MANUAL

    def sample_label(p):
        if p == MANUAL:
            return MANUAL
        if p not in stats:
            return core.file_label(p)
        s = stats[p]
        return (f"{'⭐ ' if p == best and s['matched'] else ''}{core.file_label(p)} · {pd.Timestamp.fromtimestamp(s['mtime']):%m/%d}"
                f" · 샘플 {s['samples']} · 증빙연결 {s['matched']}")

    opts = files + [MANUAL]
    if company and files:
        short = [p for p in opts if p in (best, current)]
        if st.checkbox(f"다른 파일 보기 ({len(opts) - len(short)}개)", key="show_all_samples",
                       help="이전에 돌린 15번 결과, input/ 폴더 엑셀, 직접 경로 입력까지 모두 표시합니다."):
            short = opts
        opts = short
    choice = st.selectbox("샘플 목록 엑셀", opts, index=opts.index(current), format_func=sample_label,
                          help="증빙이 가장 많이 연결되는 파일이 ⭐로 맨 위에 표시됩니다. "
                               "한 파일만 골라 아래 '시트'를 바꿔 가며 검토하면 결과가 엑셀 하나에 모입니다.")
    if choice != current:
        ss.picked = choice
        st.rerun()
    if choice == MANUAL:
        manual = st.text_input("샘플 목록 엑셀 전체 경로", value=last if last and Path(last) not in files else "")
        sample_path = Path(manual.strip().strip('"')) if manual.strip() else None
    else:
        sample_path = choice
        if sample_path in stats:
            s_ = stats[sample_path]
            st.caption(f"{pd.Timestamp.fromtimestamp(s_['mtime']):%Y-%m-%d} 저장 · 샘플 {s_['samples']}건 중 증빙 {s_['matched']}건 연결")

    reviewer = st.text_input("확인자", value=settings.get("reviewer", ""))
    doc_sheet = st.checkbox("'증빙별확인' 시트도 따로 만들기", value=settings.get("doc_sheet", False),
                            help="끄면 확인한 증빙은 판관비·운반비 등 각 샘플 시트 오른쪽 열에만 적습니다.")
    has_ocr = ocr_available()
    use_ocr = st.checkbox("묶음 PDF의 스캔 페이지 글자 인식", value=settings.get("use_ocr", True) and has_ocr, disabled=not has_ocr,
                          help="윈도우 내장 글자 인식으로 이 PC 안에서만 처리합니다. 페이지를 찾는 데만 쓰고 금액 대사에는 쓰지 않습니다."
                          if has_ocr else "이 PC에는 윈도우 한국어 글자 인식(또는 winrt 패키지)이 없습니다.")

if not sample_path or not sample_path.exists():
    st.title("📋 감사 샘플 증빙 대사")
    st.markdown("""
1. **샘플 목록**을 고르세요 — `input/` 폴더에 넣은 엑셀, 또는 journal_analyzer **15번 감사샘플링** 결과.
2. **증빙 폴더**를 입력하세요 — 파일명에 증빙번호·샘플번호·전표번호가 들어 있으면 자동 연결됩니다
   (이미지·PDF·엑셀·CSV).
3. 한 샘플에 증빙이 여러 개(파일 여러 개, 또는 한 PDF 안에 Invoice·수출신고필증·계약서 등)면
   증빙 구분표에서 페이지별 증빙종류를 정하고, 증빙마다 확인 항목을 체크합니다.
4. **적정 / 부적정 / 보류**를 누르면 `output/`에 바로 저장됩니다.
   다시 열면 이어서 검토합니다. 원본 파일은 수정하지 않습니다.
""")
    if sample_path:
        st.error(f"파일을 찾을 수 없습니다: {sample_path}")
    st.stop()

core.save_settings(**{"sample_file" + sfx: str(sample_path), "evidence_folder" + sfx: ev_folder,
                      "reviewer": reviewer, "doc_sheet": doc_sheet,
                      **({"use_ocr": use_ocr} if has_ocr else {})})

# ── 파일 열기 (파일이 바뀔 때만) ────────────────────────────────────────────
out_xlsx, out_json = core.output_paths(sample_path)
if ss.get("src") != str(sample_path):
    import openpyxl
    try:
        src_wb = openpyxl.load_workbook(sample_path, data_only=True)
        ss.sheets = {s: core.read_sheet(src_wb[s]) for s in core.review_sheets(src_wb)}
        ss.out_wb, ss.progress, ss.notice = core.prepare_output(sample_path, out_xlsx, out_json, set(ss.sheets))
    except PermissionError:
        st.error("파일이 엑셀에서 열려 있어 읽지 못했습니다. 닫은 뒤 새로고침하세요.")
        st.stop()
    except Exception as e:
        st.error(f"엑셀을 읽지 못했습니다: {e}")
        st.stop()
    ss.src = str(sample_path)
    ss.pos = {}
    ss.save_error = None
    ss.doc_sheet = None      # 아래에서 저장된 판정을 결과 엑셀에 다시 기입
    ss.importable = core.find_importable(sample_path, out_json, ss.progress, ss.sheets)

if ss.get("doc_sheet") != doc_sheet:
    core.rewrite_all(ss.out_wb, ss.progress, ss.sheets, doc_sheet)
    ss.save_error = core.save_workbook(ss.out_wb, out_xlsx)
    ss.doc_sheet = doc_sheet

sheets = ss.sheets
sheet_names = [s for s in sheets if sheets[s]["rows"]]
if not sheet_names:
    st.error("샘플 행이 있는 시트가 없습니다.")
    st.stop()

with st.sidebar:
    # 진행 건수를 선택지 글자에 넣으면 판정할 때마다 선택지가 바뀌어 첫 시트로 돌아가므로 따로 표시
    sheet = st.selectbox("시트", sheet_names, key="sheet_sel")
    if len(sheet_names) > 1:
        st.caption(" · ".join(f"{s.replace('15_감사샘플링_', '')} {len(ss.progress.get(s, {}))}/{len(sheets[s]['rows'])}"
                              for s in sheet_names))
    info = sheets[sheet]
    key_col = st.selectbox("증빙 매칭 기준 열", info["headers"],
                           index=info["headers"].index(core.default_key_col(info["headers"])))

rows = info["rows"]
prog = ss.progress.setdefault(sheet, {})
total, done = len(rows), sum(1 for r in rows if str(r["excel_row"]) in prog)
idx = min(ss.pos.get(sheet, 0), total - 1)

with st.sidebar:
    if ev_folder:
        if Path(ev_folder).is_dir():
            st.success(f"증빙 파일 {len(ev_files)}개")
        else:
            st.error("증빙 폴더를 찾을 수 없습니다")
    st.divider()
    st.metric("진행", f"{done} / {total}")
    st.progress(done / total if total else 0)
    cnt = pd.Series([prog[k]["result"] for k in prog]).value_counts() if prog else {}
    st.caption(" · ".join(f"{r} {int(cnt.get(r, 0))}" for r in core.RESULTS))
    st.caption(f"자동 저장: output/{out_xlsx.name}")
    if out_xlsx.exists():
        st.download_button("💾 결과 엑셀 받기", out_xlsx.read_bytes(), file_name=out_xlsx.name,
                           width="stretch")
    if ss.get("save_error"):
        st.warning(ss.save_error)
if ss.get("notice"):
    st.info(ss.notice)

if sample_path in stats and stats[sample_path]["matched"] < stats[best]["matched"]:
    bc = st.columns([4, 1])
    bc[0].error(f"**샘플 목록을 확인하세요.** 지금 파일 [{sample_path.name}]은 증빙 {stats[sample_path]['matched']}건만 연결되는데, "
                f"**{core.file_label(best)}** 은 {stats[best]['matched']}건이 연결됩니다. 이미 한 판정은 지워지지 않습니다.")
    if bc[1].button("맞는 파일로 바꾸기", type="primary", width="stretch"):
        ss.picked = best
        st.rerun()

# 같은 회사의 다른 파일(통합/15번 단독)에서 이미 한 판정 — 그 뒤 여기서 판정한 샘플은 제외
importable = {s: {k: e for k, e in v.items() if k not in ss.progress.get(s, {})}
              for s, v in (ss.get("importable") or {}).items()}
n_imp = sum(len(v) for v in importable.values())
if n_imp:
    detail = ", ".join(f"{s.replace(core.SAMPLING_PREFIX + '_', '')} {len(v)}건" for s, v in importable.items() if v)
    ic = st.columns([4, 1])
    ic[0].info(f"같은 회사의 다른 검토결과에 같은 샘플의 판정이 있습니다: {detail}. "
               f"가져오면 이 파일 하나로 합쳐집니다(이미 판정한 샘플은 바꾸지 않음).")
    if ic[1].button(f"판정 {n_imp}건 가져오기", type="primary", width="stretch"):
        for s, v in importable.items():
            ss.progress.setdefault(s, {}).update(v)
        core.save_progress(out_json, ss.progress)
        core.rewrite_all(ss.out_wb, ss.progress, sheets, doc_sheet)
        ss.save_error = core.save_workbook(ss.out_wb, out_xlsx)
        st.rerun()


def go(i):
    ss.pos[sheet] = max(0, min(total - 1, i))


rules = core.load_rules()
type_names = list(rules["types"])

# ── 본문 ────────────────────────────────────────────────────────────────────
row = rows[idx]
erow = str(row["excel_row"])
rk = f"{sheet}|{erow}"                       # 이 샘플 위젯 키 접두어
saved = prog.get(erow, {})
saved_docs = saved.get("docs", [])
key_val = core._norm(row["values"].get(key_col))
matches = core.match_evidence(ev_files, key_val) if ev_files else []
match_how = key_col
if ev_files and not matches and "No" in row["values"]:
    # 회사가 '시트명_No'(판관비_1.20260710_건강보험.pdf)나 'No. 시트명_거래처_일자' 규칙으로 증빙을 준 경우
    matches = core.match_by_sheet_no(ev_files, sheet, row["values"]["No"],
                                     row["values"].get("전표일자"))
    match_how = "시트명_No"
account = core._norm(row["values"].get("계정명")) or sheet.replace(core.SAMPLING_PREFIX + "_", "")

top = st.columns([3, 1, 1, 1, 2])
top[0].subheader(f"{sheet.replace(core.SAMPLING_PREFIX + '_', '')} — {idx + 1} / {total}")
if top[1].button("⬅️ 이전", disabled=idx == 0, width="stretch"):
    go(idx - 1); st.rerun()
if top[2].button("다음 ➡️", disabled=idx >= total - 1, width="stretch"):
    go(idx + 1); st.rerun()
pending = [i for i, r in enumerate(rows) if str(r["excel_row"]) not in prog]
nxt = next((i for i in pending if i > idx), pending[0] if pending else None)
if top[3].button("미완료로", disabled=nxt is None, width="stretch", help="다음 미판정 샘플로 이동"):
    go(nxt); st.rerun()
jump = top[4].number_input("이동", 1, total, idx + 1, label_visibility="collapsed", key=f"jump_{rk}")
if jump != idx + 1:
    go(jump - 1)
    st.rerun()

left, right = st.columns([1, 3], gap="large")
with left:
    st.markdown(f'<div class="key-box"><div style="font-size:.8rem;color:#555">{key_col}</div>{key_val or "(빈칸)"}</div>',
                unsafe_allow_html=True)
    if saved.get("result"):
        st.markdown(f'현재 판정: <span class="badge b-{saved["result"]}">{saved["result"]}</span>'
                    f' <span style="color:#888;font-size:.8rem">{saved.get("time", "")}</span>',
                    unsafe_allow_html=True)
    skip = set(core.EVID15_COLS) | set(core.GENERIC_COLS) | set(core.DETAIL_COLS) | {key_col}
    for k, v in row["values"].items():
        if k in skip:
            continue
        if isinstance(v, (int, float)) and not isinstance(v, bool) and any(w in k for w in ("금액", "차변", "대변")):
            txt = f"{v:,.0f}"
        else:
            txt = core._norm(v)
        st.markdown(f"**{k}**  \n{txt if txt else '-'}")

need_pages = []    # 묶음 PDF인데 이 샘플의 페이지를 아직 정하지 않은 파일
docs = []          # 화면에서 정한 증빙 묶음: {file, pages, type, n}
with right:
    st.subheader("🖼️ 증빙")
    if not ev_folder:
        st.info("👈 사이드바에 증빙 폴더 경로를 입력하세요.")
    else:
        others = [p for p in ev_files if p not in matches]
        fname = lambda p: str(p.relative_to(ev_folder)) if Path(ev_folder) in p.parents else p.name  # noqa: E731
        default = list(dict.fromkeys([d["file"] for d in saved_docs] or saved.get("files") or [fname(p) for p in matches]))
        all_names = [fname(p) for p in matches + others]
        chosen_names = st.multiselect(
            "연결된 증빙 (자동 매칭 — 틀리거나 빠진 파일은 직접 고르세요)", all_names,
            default=[n for n in default if n in all_names], key=f"files_{rk}")
        chosen = [p for p in matches + others if fname(p) in chosen_names]
        if not matches and not saved_docs and not saved.get("files"):
            # 번호는 같은데 일자가 다른 증빙이 있으면 다른 샘플 목록을 고른 경우가 많다
            wrong_day = core.match_by_sheet_no(ev_files, sheet, row["values"].get("No"))
            if wrong_day:
                msg = (f"번호가 같은 증빙 [{wrong_day[0].name}]이 있지만 파일명 일자가 전표일자"
                       f"({core._norm(row['values'].get('전표일자'))})와 달라 연결하지 않았습니다.")
                st.error(msg)
            else:
                st.warning(f"파일명에 [{key_val or '(빈칸)'}]가 들어 있거나 '시트명_No' 규칙에 맞는 증빙이 없습니다. 위에서 직접 고르세요.")
        elif matches and match_how == "시트명_No":
            st.caption("‘시트명_No’ 파일명 규칙으로 연결됨")
        if chosen:
            tabs = st.tabs([p.name for p in chosen]) if len(chosen) > 1 else [st.container()]
            for fi, (t, p) in enumerate(zip(tabs, chosen)):
                with t:
                    fn = fname(p)
                    n_pages, auto_docs, n_text = file_info(p, rules)
                    # 이 파일 안의 증빙 구분 — 저장된 값 > 자동 추정
                    prev = [d for d in saved_docs if d["file"] == fn]
                    bundle, cands, focus, marks = False, [], None, {}
                    if p.suffix.lower() in core.PDF_EXT and n_pages > 1:
                        used = core.used_pages(ss.progress, fn, n_pages, (sheet, erow))
                        # 파일명에 번호가 여럿이거나, 이름으로 연결되지 않아 직접 고른 PDF는 묶음으로 본다
                        guess = len(core.parse_sheet_no(p)[1]) > 1 or p not in matches or bool(used)
                        if prev:
                            guess = guess and all(d["pages"] for d in prev)
                        bundle = st.checkbox("여러 샘플을 묶은 PDF (이 샘플의 페이지만 증빙으로 기록)", value=guess,
                                             key=f"bundle_{rk}|{fn}",
                                             help="켜면 전표의 금액·일자·거래처·샘플번호가 있는 페이지를 찾아 채웁니다. "
                                                  "PDF 전체가 이 샘플의 증빙이면 끄세요.")
                    if bundle:
                        mt = p.stat().st_mtime
                        b_texts, ocr_failed = bundle_texts(str(p), mt, use_ocr)
                        cands = core.find_sample_pages(core.page_facts(b_texts), row["values"], used)
                        fill = core.autofill_pages(cands)
                        marks = {pg: f" ({', '.join(who)})" for pg, who in used.items()}
                        for h in cands:
                            marks[h["page"]] = " ★" + marks.get(h["page"], "")
                        focus = ([pg for d in prev for pg in core.parse_pages(d["pages"], n_pages)]
                                 or [h["page"] for h in cands])
                        if cands:
                            st.success("후보 페이지(★): " + " / ".join(f"p.{h['page']} — {'·'.join(h['why'])} 일치" for h in cands[:8])
                                       + (f" 외 {len(cands) - 8}쪽" if len(cands) > 8 else "")
                                       + (". 이어지는 앞뒤 쪽도 확인하고 아래 표를 고치세요." if fill else
                                          ". 금액은 확인되지 않아 표를 채우지 않았습니다. 맞는 쪽을 보고 페이지를 직접 적어 주세요."))
                        else:
                            st.warning("이 샘플의 금액·일자·거래처와 맞는 페이지를 찾지 못했습니다. 아래 표에 페이지를 직접 적어 주세요.")
                        if n_text < n_pages:
                            blank = [i for i, t in enumerate(b_texts, 1) if not t.strip()]
                            if use_ocr:
                                st.caption(f"스캔 {n_pages - n_text}쪽은 글자 인식으로 찾았습니다 — 잘못 읽을 수 있으니 금액은 증빙에서 직접 확인하세요."
                                           + (f" 읽지 못한 쪽: {core.pages_label(blank, 0)}" if blank else "")
                                           + (f" (인식 오류: {core.pages_label(ocr_failed, 0)})" if ocr_failed else ""))
                            else:
                                st.caption(f"글자를 읽을 수 없는 스캔 페이지가 {n_pages - n_text}쪽 있습니다(전체 {n_pages}쪽) — 이 페이지는 자동으로 찾지 못합니다.")
                        if used:
                            st.caption("썸네일 괄호 안 = 이미 그 페이지를 증빙으로 쓴 다른 샘플")
                    fk = f"{rk}|{fn}" + ("|묶음" if bundle else "")
                    show_file(p, fk, n_pages, focus, marks)
                    if bundle and not prev:
                        init = [{"페이지": core.pages_label(d["pages"], 0), "증빙종류": d["type"]}
                                for d in core.candidate_docs(fill, b_texts, rules)]
                        how = "후보 페이지로 채움" if fill else "페이지를 직접 적으세요"
                    elif prev:
                        init = [{"페이지": d["pages"], "증빙종류": d["type"]} for d in prev]
                        how = "저장된 구분"
                    else:
                        init = [{"페이지": core.pages_label(d["pages"], n_pages), "증빙종류": d["type"]} for d in auto_docs]
                        how = (f"자동 추정(글자 있는 페이지 {n_text}/{n_pages}쪽, 나머지는 파일명 기준)"
                               if p.suffix.lower() in core.PDF_EXT else "자동 추정(파일명 기준)")
                    st.markdown(f"**이 파일의 증빙 구분** <span style='color:#888;font-size:.8rem'>— {how}. "
                                f"한 PDF에 여러 증빙이 있으면 줄을 추가해 페이지를 나누세요(예: 1 / 2-3 / 4-6, {'페이지 필수' if bundle else '빈칸=전체'}).</span>",
                                unsafe_allow_html=True)
                    ed = st.data_editor(
                        pd.DataFrame(init, columns=["페이지", "증빙종류"]), num_rows="dynamic", hide_index=True,
                        key=f"split_{fk}",
                        column_config={
                            "페이지": st.column_config.TextColumn("페이지", help="예: 1-2,4 / 빈칸=전체", width="small"),
                            "증빙종류": st.column_config.SelectboxColumn("증빙종류", options=type_names, width="medium"),
                        })
                    n_docs = len(docs)
                    for _, r in ed.iterrows():
                        pg, ty = core._norm(r.get("페이지")), core._norm(r.get("증빙종류"))
                        if pg in ("None", "nan"):
                            pg = ""
                        if ty in ("None", "nan"):
                            ty = ""
                        if not pg and not ty and len(ed) > 1:
                            continue
                        if bundle and not core.parse_pages(pg or "-", n_pages):
                            continue   # 묶음 PDF는 페이지 없는 줄을 전체로 보지 않는다
                        docs.append({"file": fn, "pages": core.pages_label(core.parse_pages(pg, n_pages), n_pages),
                                     "type": ty})
                    if bundle and len(docs) == n_docs:
                        need_pages.append(p.name)

# ── 증빙별 확인표 ────────────────────────────────────────────────────────────
st.divider()
groups = core.required_groups(account, rules)
missing = core.missing_required(groups, [d["type"] for d in docs])
if groups:
    have = {d["type"] for d in docs}
    status = " · ".join(f"{' 또는 '.join(g)} {'✅' if have.intersection(g) else '❌'}" for g in groups)
    st.markdown(f"**필수 증빙** ({account}): {status}")
else:
    st.caption(f"필수 증빙 규칙 없음 ({account}) — evidence_rules.xlsx [필수증빙] 시트에 추가할 수 있습니다.")

st.subheader("증빙별 확인")
doc_entries = []
if not docs:
    st.caption("연결된 증빙이 없습니다.")
for di, d in enumerate(docs):
    ty = d["type"] or core.ETC_TYPE
    items = rules["types"].get(ty, rules["types"][core.ETC_TYPE])["items"]
    old = next((s for s in saved_docs if s["file"] == d["file"] and s["pages"] == d["pages"] and s["type"] == d["type"]), {})
    dk = f"{rk}|{d['file']}|{d['pages']}|{d['type']}|{di}"
    with st.container(border=True):
        st.markdown(f"**📄 {d['type'] or '종류 미지정(기타)'}** · {d['file']}{' · p.' + d['pages'] if d['pages'] else ''}")
        per = 5
        checked = []
        for start in range(0, len(items), per):
            cols = st.columns(per)
            for j, it in enumerate(items[start:start + per]):
                if cols[j].checkbox(it, value=it in old.get("checked", []), key=f"ck|{dk}|{it}"):
                    checked.append(it)
        note = st.text_input("이 증빙 메모", value=old.get("note", ""), key=f"nt|{dk}",
                             placeholder="예: 인보이스 금액 USD 12,000 = 전표 외화금액, 선적일 6/28 (기간귀속 적정)",
                             label_visibility="collapsed")
    doc_entries.append({**d, "checked": checked, "unchecked": [i for i in items if i not in checked], "note": note})

st.subheader("감사 판정")
c1, c2 = st.columns([4, 1])
memo = c1.text_area("종합 메모 / 예외사항", value=saved.get("memo", ""), height=80,
                    placeholder="예: 세금계산서 일자 하루 차이 있으나 귀속시기 문제없음", key=f"memo_{rk}")
approval = c2.checkbox("승인(결재) 확인", value=saved.get("approval", False), key=f"ap_{rk}")


def judge(result):
    entry = {"result": result, "docs": doc_entries, "missing": missing, "approval": approval, "memo": memo,
             "reviewer": reviewer, "key": key_val, "no": row["values"].get("No"), "account": account,
             "time": pd.Timestamp.now().strftime("%Y-%m-%d %H:%M")}
    prog[erow] = entry
    core.save_progress(out_json, ss.progress)
    core.write_judgment(ss.out_wb, sheet, info, int(erow), entry)
    core.update_doc_sheet(ss.out_wb, ss.progress, list(sheets), doc_sheet)
    ss.save_error = core.save_workbook(ss.out_wb, out_xlsx)
    ss.confirm = None
    after = [i for i, r in enumerate(rows) if str(r["excel_row"]) not in prog]
    go(next((i for i in after if i > idx), after[0] if after else idx))
    st.rerun()


if need_pages:
    st.warning(f"묶음 PDF에서 이 샘플의 페이지를 정해야 적정으로 판정할 수 있습니다: {', '.join(need_pages)}")
if ss.get("confirm") == rk and not need_pages:
    st.warning(f"필수 증빙이 빠져 있습니다: {', '.join(missing)}. 그래도 적정으로 판정할까요? "
               f"(누락 내용은 예외사항에 함께 기록됩니다)")
    cc = st.columns([1, 1, 4])
    if cc[0].button("그래도 적정", type="primary", width="stretch"):
        judge("적정")
    if cc[1].button("취소", width="stretch"):
        ss.confirm = None
        st.rerun()
else:
    b = st.columns([1, 1, 1, 3])
    if b[0].button("✅ 적정", type="primary", width="stretch", disabled=bool(need_pages)):
        if missing:
            ss.confirm = rk
            st.rerun()
        judge("적정")
    if b[1].button("❌ 부적정", width="stretch"):
        judge("부적정")
    if b[2].button("⏸️ 보류", width="stretch"):
        judge("보류")
if done == total:
    st.success("이 시트의 모든 샘플을 판정했습니다.")
