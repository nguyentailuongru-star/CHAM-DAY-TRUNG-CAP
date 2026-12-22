"""
Dựng ảnh đề bài từ chính file đáp án: Word xuất PDF (đúng như Word hiển thị) -> PyMuPDF
chuyển mỗi trang thành ảnh WebP không mất dữ liệu (lossless: giống hệt PNG, nhẹ ~1/3).
Ảnh lưu ở data/cache/render/<Wx>/ kèm manifest.json (mã băm file đáp án) để chỉ dựng lại
khi đáp án thay đổi.
"""
from __future__ import annotations

import hashlib
import json
import shutil
import threading
import uuid

import pymupdf
from PIL import Image

import config
from word_extract import WordError, WordInstance

RENDER_DIR = config.DATA_DIR / "cache" / "render"
DPI = 130
EXT = ".webp"            # ảnh trang: WebP lossless (chữ đen nền trắng -> nhỏ hơn PNG ~3 lần, không mờ chữ)


def save_page(pix, path):
    Image.frombytes("RGB", (pix.width, pix.height), pix.samples).save(path, "WEBP", lossless=True, method=4)


def _fingerprint(path) -> str:
    return hashlib.sha1(path.read_bytes()).hexdigest()


def render_key(exercise: str, word: WordInstance, timeout: int | None = None) -> dict:
    src = config.src_path(exercise)
    if not src.exists():
        raise FileNotFoundError(f"Chưa có file đáp án {src.name}")
    fp = _fingerprint(src)
    out = RENDER_DIR / exercise
    manifest = out / "manifest.json"
    if manifest.exists():
        try:
            m = json.loads(manifest.read_text(encoding="utf-8"))
            if m.get("fingerprint") == fp and all(p.endswith(EXT) and (out / p).exists() for p in m["pages"]):
                return m
        except Exception:
            pass

    timeout = timeout or config.FILE_TIMEOUT
    tag = uuid.uuid4().hex
    tmp_docx = config.WORK_DIR / f"{tag}.docx"
    tmp_pdf = config.WORK_DIR / f"{tag}.pdf"
    shutil.copyfile(src, tmp_docx)
    timed_out = threading.Event()

    def on_timeout():
        timed_out.set()
        word.kill()

    timer = threading.Timer(timeout, on_timeout)
    timer.start()
    doc = None
    try:
        doc, _ = word.open(tmp_docx)
        # ExportFormat 17 = wdExportFormatPDF; tài liệu bật nhúng phông thiếu bằng ảnh bitmap
        doc.ExportAsFixedFormat(OutputFileName=str(tmp_pdf), ExportFormat=17, OpenAfterExport=False,
                                OptimizeFor=0, Range=0, Item=0, IncludeDocProps=False, KeepIRM=True,
                                CreateBookmarks=0, DocStructureTags=False, BitmapMissingFonts=True,
                                UseISO19005_1=False)
    except Exception:
        if timed_out.is_set():
            raise WordError(f"Quá thời gian {timeout} giây khi dựng ảnh đề, đã dừng Word.") from None
        raise
    finally:
        timer.cancel()
        if doc is not None and not timed_out.is_set():
            try:
                doc.Close(0)
            except Exception:
                pass
        tmp_docx.unlink(missing_ok=True)

    try:
        out.mkdir(parents=True, exist_ok=True)
        for old in list(out.glob("*.png")) + list(out.glob(f"*{EXT}")):
            old.unlink()
        pages = []
        with pymupdf.open(tmp_pdf) as pdf:
            for i, page in enumerate(pdf, 1):
                name = f"{fp[:12]}-{i}{EXT}"
                save_page(page.get_pixmap(dpi=DPI, alpha=False), out / name)
                pages.append(name)
        m = {"fingerprint": fp, "pages": pages}
        manifest.write_text(json.dumps(m), encoding="utf-8")
        return m
    finally:
        tmp_pdf.unlink(missing_ok=True)
