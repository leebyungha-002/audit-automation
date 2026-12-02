"""감사 샘플 증빙 대사 앱 (Streamlit).

실행: run_app.bat 또는 런처 [증빙 대사] → 브라우저에서 열림.
샘플 목록(input/ 엑셀 또는 journal_analyzer 15번 감사샘플링 결과)과 증빙 폴더를 고르면
샘플마다 전표 정보와 증빙(이미지·PDF·엑셀)을 나란히 보여주고, 판정할 때마다
output/<원본명>_검토결과.xlsx(+ 진행 .json)에 자동 저장한다.
"""
import sys
from pathlib import Path

import pandas as pd
import streamlit as st

sys.path.insert(0, str(Path(__file__).resolve().parent))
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


@st.cache_data(show_spinner=False, max_entries=128)
def pdf_page_png(path, mtime, page, dpi):
    import pymupdf
    with pymupdf.open(path) as doc:
        return doc[page].get_pixmap(dpi=dpi).tobytes("png")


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


def show_evidence(path: Path, key):
    ext = path.suffix.lower()
    mtime = path.stat().st_mtime
    st.caption(f"📎 {path.name}")
    try:
        if ext in core.IMAGE_EXT:
            st.image(str(path), width="stretch")
        elif ext in core.PDF_EXT:
            n = pdf_page_count(str(path), mtime)
            page = 1
            if n > 1:
                page = st.number_input(f"페이지 (총 {n})", 1, n, 1, key=f"pg_{key}_{path.name}")
            st.image(pdf_page_png(str(path), mtime, page - 1, 150), width="stretch")
        else:
            sheets = read_table(str(path), mtime)
            names = list(sheets)
            tabs = st.tabs(names) if len(names) > 1 else [st.container()]
            for t, n in zip(tabs, names):
                with t:
                    st.dataframe(sheets[n].fillna(""), height=520, hide_index=False)
        with open(path, "rb") as f:
            st.download_button("원본 파일 열기(다운로드)", f.read(), file_name=path.name,
                               key=f"dl_{key}_{path.name}")
    except Exception as e:
        st.error(f"증빙을 표시하지 못했습니다: {e}")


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

    files = core.list_sample_files(company)
    labels = [core.file_label(p) for p in files]
    last = settings.get("sample_file" + sfx, "")
    opts = ["(직접 경로 입력)"] + labels
    if last and Path(last) in files:
        default_idx = files.index(Path(last)) + 1
    else:   # 처음 열면 그 회사 결과 중 첫 파일(통합 분석결과 우선)
        default_idx = 1 if files and company and files[0].parent.parent.name == company else 0
    if company and not any(p.parent.parent.name == company for p in files):
        st.warning(f"{company}의 15번 감사샘플링 결과가 없습니다. journal_analyzer에서 15번을 먼저 실행하거나 직접 경로를 입력하세요.")
    choice = st.selectbox("샘플 목록 엑셀", opts, index=default_idx,
                          help="선택한 회사의 15번 감사샘플링 결과와 input/ 폴더 엑셀이 표시됩니다.")
    if choice == opts[0]:
        manual = st.text_input("샘플 목록 엑셀 전체 경로", value=last if last and Path(last) not in files else "")
        sample_path = Path(manual.strip().strip('"')) if manual.strip() else None
    else:
        sample_path = files[labels.index(choice)]

    ev_folder = st.text_input("증빙 폴더 경로 (하위 폴더 포함)", value=settings.get("evidence_folder" + sfx, ""))
    ev_folder = ev_folder.strip().strip('"')
    reviewer = st.text_input("확인자", value=settings.get("reviewer", ""))

if not sample_path or not sample_path.exists():
    st.title("📋 감사 샘플 증빙 대사")
    st.markdown("""
1. **샘플 목록**을 고르세요 — `input/` 폴더에 넣은 엑셀, 또는 journal_analyzer **15번 감사샘플링** 결과.
2. **증빙 폴더**를 입력하세요 — 파일명에 증빙번호·샘플번호·전표번호가 들어 있으면 자동 연결됩니다
   (이미지·PDF·엑셀·CSV).
3. 샘플마다 대사 항목을 체크하고 **적정 / 부적정 / 보류**를 누르면 `output/`에 바로 저장됩니다.
   다시 열면 이어서 검토합니다. 원본 파일은 수정하지 않습니다.
""")
    if sample_path:
        st.error(f"파일을 찾을 수 없습니다: {sample_path}")
    st.stop()

core.save_settings(**{"sample_file" + sfx: str(sample_path), "evidence_folder" + sfx: ev_folder,
                      "reviewer": reviewer})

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

ev_files = core.scan_evidence(ev_folder) if ev_folder else []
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


def go(i):
    ss.pos[sheet] = max(0, min(total - 1, i))


# ── 본문 ────────────────────────────────────────────────────────────────────
row = rows[idx]
erow = str(row["excel_row"])
saved = prog.get(erow, {})
key_val = core._norm(row["values"].get(key_col))
matches = core.match_evidence(ev_files, key_val) if ev_files else []
match_how = key_col
if ev_files and not matches and "No" in row["values"]:
    # 회사가 '시트명_No' 규칙(예: 판관비_1.20260710_건강보험.pdf)으로 증빙을 준 경우
    matches = core.match_by_sheet_no(ev_files, sheet, row["values"]["No"])
    match_how = "시트명_No"

top = st.columns([3, 1, 1, 1, 2])
top[0].subheader(f"{sheet} — {idx + 1} / {total}")
top[1].button("⬅️ 이전", on_click=go, args=(idx - 1,), disabled=idx == 0, width="stretch")
top[2].button("다음 ➡️", on_click=go, args=(idx + 1,), disabled=idx >= total - 1, width="stretch")
pending = [i for i, r in enumerate(rows) if str(r["excel_row"]) not in prog]
nxt = next((i for i in pending if i > idx), pending[0] if pending else None)
top[3].button("미완료로", on_click=go, args=(nxt if nxt is not None else idx,),
              disabled=nxt is None, width="stretch", help="다음 미판정 샘플로 이동")
jump = top[4].number_input("이동", 1, total, idx + 1, label_visibility="collapsed", key=f"jump_{sheet}_{idx}")
if jump != idx + 1:
    go(jump - 1)
    st.rerun()

left, right = st.columns([2, 3], gap="large")
with left:
    st.markdown(f'<div class="key-box"><div style="font-size:.8rem;color:#555">{key_col}</div>{key_val or "(빈칸)"}</div>',
                unsafe_allow_html=True)
    if saved.get("result"):
        st.markdown(f'현재 판정: <span class="badge b-{saved["result"]}">{saved["result"]}</span>'
                    f' <span style="color:#888;font-size:.8rem">{saved.get("time", "")}</span>',
                    unsafe_allow_html=True)
    skip = set(core.EVID15_COLS) | set(core.GENERIC_COLS) | {key_col}
    shown = {k: core._norm(v) for k, v in row["values"].items() if k not in skip}
    for k, v in shown.items():
        if isinstance(row["values"][k], (int, float)) and not isinstance(row["values"][k], bool) \
                and any(w in k for w in ("금액", "차변", "대변")):
            v = f"{row['values'][k]:,.0f}"
        st.markdown(f"**{k}**  \n{v if v else '-'}")

with right:
    st.subheader("🖼️ 증빙")
    if not ev_folder:
        st.info("👈 사이드바에 증빙 폴더 경로를 입력하세요.")
        chosen = []
    else:
        others = [p for p in ev_files if p not in matches]
        fname = lambda p: str(p.relative_to(ev_folder)) if Path(ev_folder) in p.parents else p.name  # noqa: E731
        default = saved.get("files") or [fname(p) for p in matches]
        all_names = [fname(p) for p in matches + others]
        chosen_names = st.multiselect(
            "연결된 증빙 (자동 매칭 — 틀리면 직접 고르세요)", all_names,
            default=[n for n in default if n in all_names], key=f"files_{sheet}_{erow}")
        chosen = [p for p in matches + others if fname(p) in chosen_names]
        if not matches and not saved.get("files"):
            st.warning(f"파일명에 [{key_val or '(빈칸)'}]가 들어 있거나 '시트명_No' 규칙에 맞는 증빙이 없습니다. 위에서 직접 고르세요.")
        elif matches and match_how == "시트명_No":
            st.caption("‘시트명_No’ 파일명 규칙으로 연결됨")
        if chosen:
            tabs = st.tabs([p.name for p in chosen]) if len(chosen) > 1 else [st.container()]
            for t, p in zip(tabs, chosen):
                with t:
                    show_evidence(p, f"{sheet}_{erow}")

st.divider()
st.subheader("감사 판정")
c1, c2 = st.columns([3, 2])
with c1:
    st.markdown("**대사 확인 체크리스트**")
    ck_cols = st.columns(len(core.CHECK_ITEMS) + 1)
    checks = {k: ck_cols[i].checkbox(k, value=saved.get("checks", {}).get(k, False), key=f"ck_{sheet}_{erow}_{k}")
              for i, k in enumerate(core.CHECK_ITEMS)}
    approval = ck_cols[-1].checkbox("승인 확인", value=saved.get("approval", False), key=f"ap_{sheet}_{erow}")
    memo = st.text_area("감사 메모 / 예외사항", value=saved.get("memo", ""), height=90,
                        placeholder="예: 세금계산서 일자 하루 차이 있으나 귀속시기 문제없음", key=f"memo_{sheet}_{erow}")
with c2:
    ev_types = ["", "세금계산서", "계산서", "신용카드전표", "현금영수증", "계약서", "인보이스(수출)",
                "수출신고필증", "거래명세서", "입금증", "품의서", "기타"]
    prev_type = saved.get("evidence_type", "")
    if prev_type and prev_type not in ev_types:
        ev_types.append(prev_type)
    ev_type = st.selectbox("증빙종류", ev_types, index=ev_types.index(prev_type), key=f"et_{sheet}_{erow}")
    if info["mode"] == "15번":
        st.caption("15번 감사샘플링 결과: 증빙종류·증빙확인(O/X)·승인확인(O/X)·예외사항·확인자 칸에 기입됩니다.")


def judge(result):
    # 콜백은 위젯 값이 화면 변수에 반영되기 전에 돈다 → 메모를 입력하자마자 버튼을 눌러도
    # 빠지지 않게 세션 상태에서 직접 읽는다.
    w = lambda k, d: ss.get(k, d)  # noqa: E731
    entry = {"result": result,
             "checks": {k: bool(w(f"ck_{sheet}_{erow}_{k}", checks[k])) for k in core.CHECK_ITEMS},
             "approval": bool(w(f"ap_{sheet}_{erow}", approval)),
             "memo": w(f"memo_{sheet}_{erow}", memo),
             "evidence_type": w(f"et_{sheet}_{erow}", ev_type), "reviewer": reviewer,
             "files": list(w(f"files_{sheet}_{erow}", [])),
             "time": pd.Timestamp.now().strftime("%Y-%m-%d %H:%M")}
    prog[erow] = entry
    core.save_progress(out_json, ss.progress)
    core.write_judgment(ss.out_wb, sheet, info, int(erow), entry)
    ss.save_error = core.save_workbook(ss.out_wb, out_xlsx)
    after = [i for i, r in enumerate(rows) if str(r["excel_row"]) not in prog]
    go(next((i for i in after if i > idx), after[0] if after else idx))


b = st.columns([1, 1, 1, 3])
b[0].button("✅ 적정", on_click=judge, args=("적정",), type="primary", width="stretch")
b[1].button("❌ 부적정", on_click=judge, args=("부적정",), width="stretch")
b[2].button("⏸️ 보류", on_click=judge, args=("보류",), width="stretch")
if done == total:
    st.success("이 시트의 모든 샘플을 판정했습니다.")
