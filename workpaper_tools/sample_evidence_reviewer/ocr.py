"""스캔 PDF 글자 인식 — 윈도우 내장 한국어 OCR(이 PC 안에서만 처리, 외부 전송 없음).

묶음 PDF에서 샘플별 페이지 '후보'를 찾는 데만 쓴다. 숫자를 잘못 읽을 수 있어 금액 대사 근거로 쓰지 않는다.
winrt 패키지나 한국어 OCR이 없는 PC에서는 available()이 False이고 앱은 OCR 없이 동작한다.
인식 결과는 output/ocr_cache/에 저장해 같은 파일을 다시 인식하지 않는다(파일이 바뀌면 새로 인식).
"""
import hashlib
import json
import re
from pathlib import Path

DPI = 200
MAX_SIDE = 5000     # 큰 도면 크기 스캔의 메모리 제한 (윈도우 OCR 한도 10,000픽셀)


def _engine():
    from winrt.windows.globalization import Language
    from winrt.windows.media.ocr import OcrEngine
    return OcrEngine.try_create_from_language(Language("ko"))


def available():
    try:
        return _engine() is not None
    except Exception:
        return False


def fix_numbers(text):
    """'1 , 950. 880' → '1,950,880' (OCR이 천 단위 구분을 띄우거나 점으로 읽은 것)."""
    return re.sub(r"(?<=\d)\s*[,.]\s*(?=\d{3}(?!\d))", ",", text)


def _read_page(engine, page):
    import pymupdf
    from winrt.windows.graphics.imaging import BitmapPixelFormat, SoftwareBitmap
    from winrt.windows.storage.streams import DataWriter
    zoom = min(DPI / 72, MAX_SIDE / max(page.rect.width, page.rect.height, 1))
    pm = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), colorspace=pymupdf.csGRAY, alpha=False)
    data = pm.samples
    if pm.stride != pm.width:
        data = b"".join(data[i * pm.stride:i * pm.stride + pm.width] for i in range(pm.height))
    w = DataWriter()
    w.write_bytes(data)
    bmp = SoftwareBitmap.create_copy_from_buffer(w.detach_buffer(), BitmapPixelFormat.GRAY8, pm.width, pm.height)
    res = engine.recognize_async(bmp).get()
    return fix_numbers("\n".join(line.text for line in res.lines))


def _cache_file(path, cache_dir):
    st = Path(path).stat()
    key = hashlib.sha1(f"{Path(path).resolve()}|{st.st_size}|{st.st_mtime_ns}|{DPI}".encode("utf-8")).hexdigest()[:20]
    return Path(cache_dir) / f"{key}.json"


def fill_texts(path, texts, cache_dir, progress=None):
    """글자 없는 페이지를 인식해 채운다 → (페이지별 글자, 인식에 실패한 페이지 목록).

    progress(끝난 쪽수, 인식할 쪽수)를 주면 쪽마다 부른다. 실패한 쪽은 캐시에 남기지 않아 다음에 다시 시도한다.
    """
    import pymupdf
    todo = [i for i, t in enumerate(texts) if not t.strip()]
    if not todo:
        return list(texts), []
    cf = _cache_file(path, cache_dir)
    try:
        got = {int(k): v for k, v in json.loads(cf.read_text(encoding="utf-8")).items()}
    except Exception:
        got = {}
    failed = []
    need = [i for i in todo if i not in got]
    if need:
        engine = _engine()
        with pymupdf.open(path) as doc:
            for n, i in enumerate(need, 1):
                try:
                    got[i] = _read_page(engine, doc[i])
                except Exception:
                    failed.append(i + 1)
                if progress:
                    progress(n, len(need))
        cf.parent.mkdir(parents=True, exist_ok=True)
        tmp = cf.with_suffix(".tmp")
        tmp.write_text(json.dumps(got, ensure_ascii=False), encoding="utf-8")
        tmp.replace(cf)
    return [got.get(i, t) if not t.strip() else t for i, t in enumerate(texts)], failed
