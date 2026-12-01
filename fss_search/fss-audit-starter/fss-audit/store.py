"""SQLite 저장: 내용이 바뀌면 새 버전으로 추가(이력 보존)"""
import hashlib
import json
import sqlite3
import time
from datetime import date, datetime

import fss_client
from fss_client import EXTRA_SEARCH_FIELDS, clean_html


def connect(path: str = "fss.db") -> sqlite3.Connection:
    con = sqlite3.connect(path)
    con.execute("""CREATE TABLE IF NOT EXISTS docs(
        api TEXT, content_id TEXT, hash TEXT, subject TEXT, body TEXT,
        reg_date TEXT, url TEXT, raw TEXT, fetched_at TEXT,
        UNIQUE(api, content_id, hash))""")
    # 끝난 달을 다 받았으면 기록 → 다음 실행 때 다시 호출하지 않음(하루 30회 한도 절약)
    con.execute("CREATE TABLE IF NOT EXISTS done_months(api TEXT, ym TEXT, PRIMARY KEY(api, ym))")
    return con


def save(con, api: str, items: list[dict]) -> int:
    now = datetime.now().astimezone().isoformat(timespec="seconds")
    before = con.total_changes
    with con:
        for it in items:
            raw = json.dumps(it, ensure_ascii=False, sort_keys=True)
            body = it.get("contentKor") or it.get("contentsKor") or ""
            con.execute("INSERT OR IGNORE INTO docs VALUES (?,?,?,?,?,?,?,?,?)", (
                api, str(it["contentId"]), hashlib.sha256(raw.encode()).hexdigest(),
                clean_html(it.get("subject", "")), clean_html(body),
                it.get("regDate"), it.get("originUrl"), raw, now))
    return con.total_changes - before


def _months(first: int, last: int, today: date):
    """최근 달부터 거꾸로 (년월, 시작일, 종료일, 끝난달 여부)"""
    out = []
    for year in range(first, min(last, today.year) + 1):
        for month in range(1, 13):
            start = date(year, month, 1)
            if start > today:
                break
            nxt = date(year + 1, 1, 1) if month == 12 else date(year, month + 1, 1)
            last_day = date.fromordinal(nxt.toordinal() - 1)
            out.append((f"{year}-{month:02d}", start, min(last_day, today), last_day < today))
    return out[::-1]


def collect(con, key: str, first: int, last: int, apis=None, pause: float = 1.0):
    """월별·API별 수집. (api, 년월, 수신건수, 신규/변경건수, 오류) 를 차례로 돌려준다.
    개인 인증키는 최대 조회기간 1개월(오류 030)·하루 30회(오류 033)라
    최근 달부터 한 달씩 모든 자료를 받고, 다 받은 지난 달은 기록해 다시 부르지 않는다.
    하루 한도를 넘으면 즉시 멈춘다(다음 날 같은 명령으로 이어 받기).
    한 API에서 다른 오류가 나면 그 API만 이번 실행에서 건너뛴다(다른 API는 계속)."""
    apis = list(apis or fss_client.ENDPOINTS)
    done = set(con.execute("SELECT api, ym FROM done_months").fetchall())
    failed = set()
    for ym, start, end, finished in _months(first, last, date.today()):
        for api in apis:
            if api in failed or (api, ym) in done:
                continue
            try:
                items = fss_client.fetch(api, start.isoformat(), end.isoformat(), key)
            except fss_client.FssQuotaError as e:
                yield api, ym, 0, 0, f"{e} → 오늘은 여기까지, 내일 같은 명령으로 이어서 받습니다"
                return
            except fss_client.FssApiError as e:
                failed.add(api)
                yield api, ym, 0, 0, str(e)
                continue
            changed = save(con, api, items)
            if finished:
                with con:
                    con.execute("INSERT OR IGNORE INTO done_months VALUES (?, ?)", (api, ym))
            yield api, ym, len(items), changed, None
            time.sleep(pause)


def remaining(con, first: int, last: int, apis=None) -> int:
    """아직 받지 않은 (API, 달) 수 — 이번 달은 항상 다시 받으므로 포함"""
    apis = list(apis or fss_client.ENDPOINTS)
    done = set(con.execute("SELECT api, ym FROM done_months").fetchall())
    return sum((a, ym) not in done for ym, *_ in _months(first, last, date.today()) for a in apis)


def _where(keyword: str, api: str | None) -> tuple[str, list]:
    """제목/본문/관련기준서·쟁점분야 검색 조건 (첨부파일 내용은 대상 아님)"""
    like = f"%{keyword}%"
    conds = ["subject LIKE ?", "body LIKE ?"]
    conds += [f"json_extract(raw, '$.{f}') LIKE ?" for f in EXTRA_SEARCH_FIELDS]
    sql = "(" + " OR ".join(conds) + ")"
    params = [like] * len(conds)
    if api:
        sql += " AND api = ?"
        params.append(api)
    return sql, params


def search(con, keyword: str, api: str | None = None) -> list[tuple]:
    where, params = _where(keyword, api)
    return con.execute(
        f"""SELECT api, reg_date, subject, url, fetched_at, body FROM docs
            WHERE {where} ORDER BY reg_date DESC""", params).fetchall()


def snippet(body: str, keyword: str, width: int = 60) -> str:
    """본문에서 검색어 주변만 잘라 보여준다 (없으면 앞부분)"""
    text = " ".join((body or "").split())
    i = text.find(keyword)
    if i < 0:
        return text[: width * 2] + ("…" if len(text) > width * 2 else "")
    start, stop = max(0, i - width), i + len(keyword) + width
    return ("…" if start else "") + text[start:stop] + ("…" if stop < len(text) else "")


def search_attachments(con, keyword: str, api: str | None = None) -> list[tuple[str, dict]]:
    """검색 결과 중 첨부파일이 있는 항목의 (API 구분, 원본 데이터)"""
    where, params = _where(keyword, api)
    rows = con.execute(
        f"""SELECT api, raw FROM docs
            WHERE {where} ORDER BY reg_date DESC, fetched_at DESC""", params).fetchall()
    found = [(api, json.loads(raw)) for api, raw in rows]
    return [(api, item) for api, item in found if item.get("atchfileUrl")]
