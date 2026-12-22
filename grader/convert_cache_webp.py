"""Chuyển ảnh đề trong cache từ PNG sang WebP (chạy 1 lần, khi máy chủ đang TẮT), không cần mở lại Word/PowerPoint.

  python grader/convert_cache_webp.py

- data/cache/render/<bài>/  trang Word  -> WebP lossless (giống hệt PNG, nhẹ ~1/3)
- data/cache/ppt/<bài>/     slide       -> WebP chất lượng 90 (nhẹ ~1/5)
Cập nhật manifest.json / info.json rồi mới xóa PNG. Bài nào lỗi thì giữ nguyên (lần sau hệ thống tự dựng lại).
"""
import json
import sys
from pathlib import Path

from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parent))
import config  # noqa: E402

sys.stdout.reconfigure(encoding="utf-8")
CACHE = config.DATA_DIR / "cache"


def convert(folder: Path, manifest: str, key: str, save_kw: dict) -> tuple[int, int, int]:
    """Trả về (số ảnh, byte trước, byte sau)."""
    n = before = after = 0
    for d in sorted(p for p in folder.iterdir() if p.is_dir()):
        mf = d / manifest
        if not mf.exists():
            continue
        try:
            m = json.loads(mf.read_text(encoding="utf-8"))
            names = m.get(key) or []
            if not names or all(x.endswith(".webp") for x in names):
                continue
            new, done = [], []
            for x in names:
                src = d / x
                if x.endswith(".webp"):
                    new.append(x)
                    continue
                dst = src.with_suffix(".webp")
                with Image.open(src) as im:
                    im.convert("RGB").save(dst, "WEBP", **save_kw)
                before += src.stat().st_size
                after += dst.stat().st_size
                new.append(dst.name)
                done.append(src)
            m[key] = new
            mf.write_text(json.dumps(m, ensure_ascii=False), encoding="utf-8")
            for src in done:
                src.unlink()
            n += len(done)
        except Exception as e:  # noqa: BLE001
            print(f"  {d.name}: lỗi {e} – giữ nguyên")
    return n, before, after


for name, folder, manifest, key, kw in (
        ("Trang Word", CACHE / "render", "manifest.json", "pages", dict(lossless=True, method=4)),
        ("Slide PowerPoint", CACHE / "ppt", "info.json", "slides", dict(quality=90, method=4))):
    if not folder.exists():
        continue
    n, b, a = convert(folder, manifest, key, kw)
    if n:
        print(f"{name}: {n} ảnh, {b / 1048576:.1f} MB -> {a / 1048576:.1f} MB ({a / b * 100:.0f}%)")
    else:
        print(f"{name}: không có ảnh PNG cần chuyển")
