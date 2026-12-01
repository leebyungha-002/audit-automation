"""K-IFRS 1019 종업원급여 계리평가보고서(PDF) → 구조화 데이터 추출기.

계리보고서의 표는 괘선이 없는 텍스트 배치라 표 인식(find_tables)이 되지 않는다. 그래서 PDF의 단어
좌표(pymupdf words)를 y좌표로 묶어 '행'을 만들고, 행의 왼쪽 글자는 항목명, 오른쪽 숫자는 값으로 본다.
항목명은 계리법인마다 표현이 조금씩 달라서 정확히 일치시키지 않고 핵심 단어(예: '이자비용',
'재무적가정')로 키를 부여한다. 키를 못 붙인 행도 버리지 않고 'other:<원문>' 키로 남겨 롤포워드
합계 검증에 포함시킨다 — 계리법인이 표에 행을 하나 더 넣어도 합계 검증이 틀어지지 않게 하려는 것.

추출 결과(dict) 구조:
  meta:   기준일(date), 보고서일자, 계리법인, 회사명(표지)
  pb/olb: 퇴직급여 / 기타장기종업원급여 각각
          BS(순확정급여부채 조정) · PA(사외적립자산 변동) · DBO(확정급여채무 변동)
          · PL(당기손익) · OCI(기타포괄손익) · ASSUMP(주요 가정)  →  {키: [당기, 전기]}
          SENS: {'disc'|'wage': {'shift':0.01, 'dbo':[상승,기준,하락], 'chg':[...], 'ratio':[...]}}
          MAT:  {'items':[(구분, 금액)], 'total':금액, 'wam':가중평균만기}
          labels: {표: {키: 원문항목명}},  cols: {표: [열머리]}
  census: {'일반직': [인원, 평균연령, 평균근속, 평균임금합], ...}
  disc_detail: {'pb':할인율, 'olb':할인율, 'rating':'AA+', 'expected_service':8.92,
                'spot':[(만기표시, 년수, 금리)], 'ytm':[...]}
  wage_total: 임금상승률(Base-up & 승급률)
"""
import re
from datetime import date

import pymupdf

NUM_RE = re.compile(r"^\(?-?[\d,]*\d(\.\d+)?\)?%?$")
Y_TOL = 3.0          # 같은 행으로 보는 y좌표 차이(pt)
WRAP_GAP = 9.0       # 항목명이 두 줄로 꺾인 경우 숫자행 위아래로 붙일 최대 거리(pt)

PLAN_KEYS = {"퇴직급여": "pb", "기타장기종업원급여": "olb"}
ASSUMP_TEXT_KEYS = {"승급률": "promotion", "퇴직률": "turnover", "사망률": "mortality"}
TABLE_TITLES = {
    "BS": "순확정급여부채(자산) 조정",
    "PA": "사외적립자산 변동",
    "DBO": "확정급여채무 현재가치 변동",
    "PL": "당기손익 인식 확정급여원가",
    "OCI": "기타포괄손익 인식 확정급여원가",
    "ASSUMP": "주요 보험수리적 가정",
}


def to_number(tok):
    """'(1,234)' → -1234, '4.973%' → 0.04973, '0' → 0"""
    t = tok.strip()
    neg = t.startswith("(") and t.endswith(")")
    pct = t.endswith("%")
    t = t.strip("()%").replace(",", "")
    v = float(t)
    if neg:
        v = -v
    if pct:
        v = v / 100.0
    elif v == int(v) and "." not in t:
        v = int(v)
    return v


def _norm(s):
    s = re.sub(r"\s+", "", s)
    s = re.sub(r"주\d\)", "", s)
    return s


def _is_num(tok):
    return bool(NUM_RE.match(tok))


def _build_lines(doc):
    """모든 페이지 단어를 (page, y, [(x, text)]) 행 목록으로 묶는다."""
    lines = []
    for pno, page in enumerate(doc):
        words = page.get_text("words")
        words.sort(key=lambda w: ((w[1] + w[3]) / 2, w[0]))
        cur = []
        for w in words:
            yc = (w[1] + w[3]) / 2
            if cur and abs(cur[-1][0] - yc) < Y_TOL:
                cur[-1][1].append((w[0], w[4]))
            else:
                cur.append([yc, [(w[0], w[4])]])
        footer_y = page.rect.height * 0.93   # 쪽번호·'이미지 삭제' 등 바닥글 제외
        for yc, ws in cur:
            if yc > footer_y:
                continue
            ws.sort(key=lambda t: t[0])
            lines.append({"page": pno, "y": yc, "words": ws})
    for ln in lines:
        ws = ln["words"]
        ln["text"] = " ".join(t for _, t in ws)
        ln["norm"] = _norm(ln["text"])
        # 첫 단어가 왼쪽 여백(x<200)에 있으면 '(1)', '1.' 같은 번호일 수 있어 값에서 제외.
        # 항목명이 두 줄로 꺾여 숫자만 따로 찍힌 행은 첫 단어부터 숫자 열 위치(x≥200)에 있다.
        isval = [_is_num(t) and (i > 0 or x >= 200) for i, (x, t) in enumerate(ws)]
        ln["values"] = [w for w, v in zip(ws, isval) if v]
        ln["label_words"] = [t for (x, t), v in zip(ws, isval) if not v]
        ln["label"] = _norm(" ".join(ln["label_words"]))
    return lines


# ── 항목명 → 키 ────────────────────────────────────────────────────
def _key_for(table, label):
    L = label
    if table == "BS":
        if L.startswith("순확정급여부채"):
            return "net"
        if L.startswith("사외적립자산"):
            return "assets"
        if "확정급여채무" in L:
            return "dbo"
        if "자산인식상한" in L:
            return "ceiling"
        if "국민연금" in L:
            return "npc"
    if table == "ASSUMP":
        if L.startswith("할인율"):
            return "discount"
        if L.startswith("임금상승률"):
            return "wage"
        return "other:" + L
    # 변동표/손익표 공통
    if L.startswith("기초"):
        return "begin"
    if L.startswith("기말"):
        return "end"
    if L.startswith("당기손익으로인식") or L.startswith("당기손익인식"):
        return "total"
    if L.startswith("기타포괄손익으로인식") or L.startswith("기타포괄손익인식"):
        return "total"
    if L.startswith("사외적립자산의") or L.startswith("사외적립자산수익") or L.startswith("사외적립자산손실"):
        return "remeas"
    if "과거근무원가" in L:
        return "past"
    if "근무원가" in L:
        return "service"
    if "순이자" in L:
        return "net_interest"
    if "이자비용" in L:
        return "interest"
    if "이자수익" in L:
        return "interest"
    if "기여금" in L:
        return "contrib"
    if "급여지급" in L or "퇴직급여지급" in L:
        return "benefits"
    if "인구통계" in L:
        return "demo"
    if "재무적가정" in L:
        return "fin"
    if "가정과실제" in L or "경험조정" in L:
        return "exp"
    if "자산인식상한" in L:
        return "ceiling"
    if "관계사" in L:
        return "affiliate"
    if "환율" in L:
        return "fx"
    if "사업결합" in L:
        return "biz"
    return "other:" + L


def _table_for_heading(norm):
    if not re.match(r"^\d+\)", norm):
        return None
    if "순확정급여부채(자산)의조정" in norm:
        return "BS"
    if "사외적립자산의조정" in norm or "사외적립자산의변동" in norm:
        return "PA"
    if "확정급여채무의현재가치" in norm and ("조정" in norm or "변동내역" in norm):
        return "DBO"
    if "당기손익으로인식" in norm:
        return "PL"
    if "기타포괄손익으로인식" in norm:
        return "OCI"
    if "보험수리적가정은" in norm:
        return "ASSUMP"
    if "확정급여채무의변동" in norm:
        return "SENS"
    if "만기" in norm:
        return "MAT"
    return "UNKNOWN"


def _empty_plan():
    return {"BS": {}, "PA": {}, "DBO": {}, "PL": {}, "OCI": {}, "ASSUMP": {},
            "SENS": {}, "MAT": {"items": [], "total": None, "wam": None},
            "labels": {}, "cols": {}}


def _merge_wrapped_label(lines, i):
    """숫자만 있고 항목명이 없는 행 → 바로 위/아래의 '항목명만 있는 행'을 붙여 항목명으로 쓴다."""
    ln = lines[i]
    parts = []
    for j in (i - 1, i + 1):
        if 0 <= j < len(lines):
            nb = lines[j]
            if nb["page"] == ln["page"] and abs(nb["y"] - ln["y"]) <= WRAP_GAP and not nb["values"]:
                parts.append((j, nb["label"]))
    parts.sort()
    return "".join(p for _, p in parts)


def _years_of(label):
    """'1년 6개월' → 1.5, '3개월' → 0.25"""
    y = re.search(r"(\d+)년", label)
    m = re.search(r"(\d+)개월", label)
    return (int(y.group(1)) if y else 0) + (int(m.group(1)) / 12 if m else 0)


def parse_report(pdf_path):
    doc = pymupdf.open(pdf_path)
    lines = _build_lines(doc)
    full_text = "\n".join(p.get_text() for p in doc)

    data = {"meta": {}, "pb": _empty_plan(), "olb": _empty_plan(), "census": {},
            "disc_detail": {"spot": [], "ytm": []}, "wage_total": None,
            "rate_basis": {}, "age_rates": {}}

    # ── 메타 ──
    m = re.search(r"(\d{4})\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일\s*기준", full_text)
    if m:
        data["meta"]["기준일"] = date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    m = re.search(r"(\d{4})\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일\s*\n", doc[2].get_text() if len(doc) > 2 else "")
    if m:
        data["meta"]["보고서일자"] = date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    m = re.search(r"([^\s]*계리[^\s]*[㈜(주)]+[^\s]*)", full_text)
    if m:
        data["meta"]["계리법인"] = m.group(1)
    cover = [l for l in doc[0].get_text().splitlines() if l.strip()]
    if cover:
        data["meta"]["회사명(표지)"] = cover[-1].strip()
    m = re.search(r"가중평균만기는\s*([\d.]+)\s*년", full_text)
    wam = float(m.group(1)) if m else None

    part = None
    plan = None
    table = None
    sens_sub = None
    in_spot = False
    age_cols = []

    for i, ln in enumerate(lines):
        norm = ln["norm"]
        if not norm:
            continue
        if norm.startswith("Ⅱ.") or norm.startswith("II."):
            part, plan, table = "II", None, None
            continue
        if norm.startswith("Ⅲ.") or norm.startswith("III."):
            part, plan, table = "III", None, None
            continue

        # ───── Ⅱ. 주석공시사항 ─────
        if part == "II":
            mm = re.match(r"^\d+\.(퇴직급여|기타장기종업원급여)$", norm)
            if mm:
                plan = PLAN_KEYS[mm.group(1)]
                table = None
                continue
            if plan is None:
                continue
            P = data[plan]
            tb = _table_for_heading(norm)
            if tb:
                table, sens_sub = tb, None
                continue
            if table is None or table == "UNKNOWN":
                continue
            if re.match(r"^\(단위", norm) or norm.startswith("주1)") or norm.startswith("주2)"):
                continue
            # 열머리(예: '2026년 2분기  2025년')
            if re.match(r"^\d{4}년", ln["words"][0][1]):
                cols, cur = [], []
                for _, t in ln["words"]:
                    if re.match(r"^\d{4}년", t) and cur:
                        cols.append(" ".join(cur))
                        cur = []
                    cur.append(t)
                if cur:
                    cols.append(" ".join(cur))
                P["cols"][table] = cols
                P.setdefault("colx", {})[table] = [x for x, t in ln["words"] if re.match(r"^\d{4}년", t)]
                continue

            if table == "SENS":
                if "%p" in ln["text"]:
                    if "할인율" in norm:
                        sens_sub = "disc"
                    elif "임금" in norm:
                        sens_sub = "wage"
                    elif sens_sub is None:
                        sens_sub = "disc"
                    ms = re.search(r"([\d.]+)%p", ln["text"])
                    xs = {t: x for x, t in ln["words"]}
                    up_x = next((x for x, t in ln["words"] if "상승" in t), None)
                    dn_x = next((x for x, t in ln["words"] if "하락" in t), None)
                    order = ["up", "base", "down"] if (up_x or 0) <= (dn_x or 1e9) else ["down", "base", "up"]
                    P["SENS"][sens_sub] = {"shift": float(ms.group(1)) / 100 if ms else 0.01, "order": order}
                    continue
                if norm.startswith("(1)") or norm.startswith("(2)") or norm.startswith("(3)"):
                    sens_sub = "disc" if "할인율" in norm else ("wage" if "임금" in norm else norm)
                    continue
                if sens_sub and sens_sub in P["SENS"] and ln["values"]:
                    vals = [to_number(t) for _, t in ln["values"]]
                    order = P["SENS"][sens_sub]["order"]
                    rec = dict(zip(order, vals))
                    triple = [rec.get("up"), rec.get("base"), rec.get("down")]
                    lab = ln["label"]
                    if "비율" in lab:
                        P["SENS"][sens_sub]["ratio"] = triple
                    elif "변화량" in lab or "증감" in lab:
                        P["SENS"][sens_sub]["chg"] = triple
                    elif "확정급여채무" in lab:
                        P["SENS"][sens_sub]["dbo"] = triple
                continue

            if table == "MAT":
                if not ln["values"]:
                    continue
                val = to_number(ln["values"][-1][1])
                lab = " ".join(t for t in ln["label_words"] if t not in ("일반직", "임원/계약직"))
                if _norm(lab) == "합계":
                    P["MAT"]["total"] = val
                else:
                    P["MAT"]["items"].append((lab, val))
                continue

            # 가정표의 글자값 행(예: '퇴직률  202312이후 참조율  202312이후 참조율') — 열머리 x좌표에 가까운 열로 배분
            if table == "ASSUMP" and not ln["values"]:
                lab0 = _norm(ln["words"][0][1])
                tkey = next((k for nm, k in ASSUMP_TEXT_KEYS.items() if lab0.startswith(nm)), None)
                colx = P.get("colx", {}).get("ASSUMP") or []
                if tkey and len(ln["words"]) > 1 and colx:
                    parts = [[] for _ in colx]
                    for x, t in ln["words"][1:]:
                        j = min(range(len(colx)), key=lambda k: abs(colx[k] - x))
                        parts[j].append(t)
                    vals = [" ".join(p) or None for p in parts]
                    P["ASSUMP"][tkey] = (vals + [None, None])[:2]
                    P["labels"].setdefault("ASSUMP", {})[tkey] = lab0
                continue

            # BS / PA / DBO / PL / OCI / ASSUMP
            if not ln["values"]:
                continue
            label = ln["label"] or _merge_wrapped_label(lines, i)
            if not label:
                continue
            vals = [to_number(t) for _, t in ln["values"]]
            key = _key_for(table, label)
            if table == "ASSUMP" and not any(isinstance(v, float) and abs(v) < 1 for v in vals) and key in ("discount", "wage"):
                continue
            P[table][key] = (vals + [None, None])[:2]
            P["labels"].setdefault(table, {})[key] = label
            continue

        # ───── Ⅲ. 기타 세부내역 ─────
        if part == "III":
            if re.match(r"^\d+\.", norm) and "재직자" in norm:
                table = "CENSUS"
                continue
            if re.match(r"^\d+\.보험수리적가정", norm):
                table = "ASSUMP_DETAIL"
                continue
            if re.match(r"^\(\d+\)예시연령", norm):
                table = "AGE_RATES"
                continue
            if table == "AGE_RATES":
                first = ln["words"][0][1]
                if first == "예시연령":
                    age_cols = [t for _, t in ln["words"][1:]]
                    continue
                if re.match(r"^\d{1,3}$", first) and ln["values"] and age_cols:
                    for name, (_, t) in zip(age_cols, ln["values"]):
                        data["age_rates"].setdefault(name, {})[int(first)] = to_number(t)
                    continue
                mm = re.match(r"^[a-z]\.(승급률|퇴직률|사망률):(.+)$", norm)
                if mm:
                    data["rate_basis"].setdefault(mm.group(1), " ".join(t for _, t in ln["words"][3:]))
                continue
            if table == "CENSUS":
                lab = ln["label"]
                if lab in ("일반직", "임원", "계약직", "합계") or (ln["values"] and len(ln["values"]) >= 4 and lab):
                    if len(ln["values"]) >= 4:
                        data["census"][lab] = [to_number(t) for _, t in ln["values"][:4]]
                continue
            if table == "ASSUMP_DETAIL":
                if "Spot" in ln["text"] or "수익률(YTM)" in norm:
                    in_spot = True
                    continue
                if in_spot:
                    seg = []
                    for x, t in ln["words"]:
                        if t.endswith("%") and _is_num(t):
                            lab = " ".join(seg)
                            target = "ytm" if x < 300 else "spot"
                            data["disc_detail"][target].append((lab, _years_of(lab), to_number(t)))
                            seg = []
                        else:
                            seg.append(t)
                    if not any(t.endswith("%") for _, t in ln["words"]):
                        in_spot = False
                    continue
                if norm.startswith("퇴직급여") and ln["values"]:
                    data["disc_detail"]["pb"] = to_number(ln["values"][-1][1])
                elif norm.startswith("기타장기종업원급여") and ln["values"]:
                    data["disc_detail"]["olb"] = to_number(ln["values"][-1][1])
                elif norm.startswith("채권신용등급") or norm.startswith("신용등급"):
                    skip = 2 if norm.startswith("채권") else 1
                    data["disc_detail"]["rating"] = " ".join(t for _, t in ln["words"][skip:])
                elif "기대잔존근무" in norm:
                    mm = re.search(r"([\d.]+)년", ln["text"])
                    if mm:
                        data["disc_detail"]["expected_service"] = float(mm.group(1))
                elif re.match(r"^(승급률|퇴직률|사망률)", norm) and not ln["values"] and len(ln["words"]) > 1:
                    data["rate_basis"][ln["words"][0][1]] = " ".join(t for _, t in ln["words"][1:])
                elif "승급률)" in norm and "%" in ln["text"]:
                    pv = [t for _, t in ln["words"] if t.endswith("%") and _is_num(t)]
                    if pv:
                        data["wage_total"] = to_number(pv[-1])

    data["pb"]["MAT"]["wam"] = wam
    return data
