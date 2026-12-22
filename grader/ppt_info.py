"""
Chuẩn bị đề PowerPoint từ đáp án PPn.pptx:
  - ảnh từng slide (WebP chất lượng 90, nhẹ ~1/5 PNG) để hiển thị cho sinh viên (không copy được chữ)
  - media.zip: các hình ảnh có trong đáp án (sinh viên cần để làm lại bài)
Lưu ở data/cache/ppt/<PPn>/, chỉ làm lại khi file đáp án thay đổi.
"""
from __future__ import annotations

import hashlib
import json
import shutil
import uuid
import zipfile

from PIL import Image

import config
from ppt_grade import PptInstance, _with_timeout

OUT_DIR = config.DATA_DIR / "cache" / "ppt"
IMG_EXT = (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff")
WIDTH = 1280
EXT = ".webp"            # PowerPoint chỉ xuất PNG -> chuyển sang WebP (nền theme nhiều màu: PNG rất nặng)


def to_webp(png, dst):
    with Image.open(png) as im:
        im.convert("RGB").save(dst, "WEBP", quality=90, method=4)
    png.unlink()


def ppt_info(exercise: str, inst: PptInstance) -> dict:
    src = config.src_path(exercise)
    if not src.exists():
        raise FileNotFoundError(f"Chưa có file {src.name}")
    fp = hashlib.sha1(src.read_bytes()).hexdigest()
    out = OUT_DIR / exercise
    manifest = out / "info.json"
    if manifest.exists():
        try:
            m = json.loads(manifest.read_text(encoding="utf-8"))
            if m.get("fingerprint") == fp and all(s.endswith(EXT) and (out / s).exists() for s in m["slides"]):
                return m
        except Exception:
            pass

    out.mkdir(parents=True, exist_ok=True)
    for old in list(out.glob("*.png")) + list(out.glob(f"*{EXT}")) + list(out.glob("media-*.zip")):
        old.unlink()
    tmp = config.WORK_DIR / f"{uuid.uuid4().hex}.pptx"
    shutil.copyfile(src, tmp)

    def work():
        p = inst.open(tmp)
        h = round(WIDTH * p.PageSetup.SlideHeight / p.PageSetup.SlideWidth)
        names, title = [], ""
        for s in p.Slides:
            png = out / f"{fp[:12]}-{s.SlideIndex}.png"
            s.Export(str(png.resolve()), "PNG", WIDTH, h)
            name = png.with_suffix(EXT).name
            to_webp(png, out / name)
            names.append(name)
        # tiêu đề bài: chữ lớn nhất trên slide 1
        try:
            best = 0
            for sh in p.Slides(1).Shapes:
                if sh.HasTextFrame and sh.TextFrame.HasText:
                    sz = float(sh.TextFrame.TextRange.Font.Size)
                    if sz > best:
                        best, title = sz, sh.TextFrame.TextRange.Text
        except Exception:
            pass
        return names, title

    try:
        slides, title = _with_timeout(inst, work, config.FILE_TIMEOUT * 2)
    finally:
        tmp.unlink(missing_ok=True)

    # Hình ảnh đặt trên slide của đáp án -> media.zip. Bỏ qua ảnh thuộc theme/slide master/layout
    # (nền, hoa văn của mẫu thiết kế): sinh viên có sẵn khi chọn đúng theme.
    media = None
    with zipfile.ZipFile(src) as z:
        rels = " ".join(z.read(n).decode("utf-8", "ignore") for n in z.namelist()
                        if n.startswith("ppt/slides/_rels/") and n.endswith(".rels"))
        imgs = [n for n in z.namelist() if n.startswith("ppt/media/") and n.lower().endswith(IMG_EXT)
                and f"media/{n.rsplit('/', 1)[-1]}\"" in rels]
        if imgs:
            media = f"media-{fp[:12]}.zip"
            with zipfile.ZipFile(out / media, "w", zipfile.ZIP_DEFLATED) as zo:
                for i, n in enumerate(sorted(imgs), 1):
                    ext = n.rsplit(".", 1)[-1].lower()
                    zo.writestr(f"{exercise}_hinh{i}.{ext}", z.read(n))
    m = {"fingerprint": fp, "exercise": exercise, "slides": slides, "media": media,
         "media_count": len(imgs) if media else 0,
         "title": " ".join(title.replace("\r", " ").replace("\x0b", " ").split())[:100]}
    manifest.write_text(json.dumps(m, ensure_ascii=False), encoding="utf-8")
    return m
