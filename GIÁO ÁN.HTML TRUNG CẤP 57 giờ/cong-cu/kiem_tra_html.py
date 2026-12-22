# -*- coding: utf-8 -*-
"""Kiểm tra HTML bằng Edge (playwright, channel msedge).
  python kiem_tra_html.py deck <thu-muc-anh> <tep.html> [...]   -> đo tràn từng slide ở 1366x768 và 1920x1080, chụp ảnh 1366
  python kiem_tra_html.py phieu <thu-muc-anh> <tep.html> [...]  -> in PDF A4, đếm trang (yêu cầu <= 2), ảnh trang
"""
import sys
from pathlib import Path

import fitz
from playwright.sync_api import sync_playwright

VIEWS = [(1366, 768), (1920, 1080)]


def kiem_deck(page, f, out, shots=True):
    loi = []
    url = Path(f).resolve().as_uri()
    for w, h in VIEWS:
        page.set_viewport_size({"width": w, "height": h})
        page.goto(url)
        page.wait_for_timeout(300)
        n = page.evaluate("SL.length")
        for k in range(n):
            page.evaluate(f"go({k})")
            page.wait_for_timeout(650 if (shots and w == 1366) else 120)
            r = page.evaluate("""()=>{const st=document.getElementById('st');const s=SL[i];
              let wide=[];s.querySelectorAll('*').forEach(el=>{const b=el.getBoundingClientRect();if(b.width>0&&b.right>st.getBoundingClientRect().right+2&&!el.closest('.tw,pre'))wide.push(el.tagName+'.'+el.className)});
              return {v:st.scrollHeight-st.clientHeight,h:wide.slice(0,3),t:s.dataset.t}}""")
            if r["v"] > 4:
                loi.append(f"{w}x{h} slide {k + 1} '{r['t']}': tràn dọc {r['v']}px")
            if r["h"]:
                loi.append(f"{w}x{h} slide {k + 1} '{r['t']}': tràn ngang {r['h']}")
            if shots and w == 1366:
                page.screenshot(path=str(Path(out) / f"{Path(f).stem}_s{k + 1:02d}.png"))
    return n, loi


def kiem_phieu(page, f, out):
    page.set_viewport_size({"width": 1000, "height": 1200})
    page.goto(Path(f).resolve().as_uri())
    page.wait_for_timeout(200)
    pdf = Path(out) / (Path(f).stem + ".pdf")
    page.pdf(path=str(pdf), format="A4", print_background=True, prefer_css_page_size=True)
    d = fitz.open(str(pdf))
    n = d.page_count
    for i, pg in enumerate(d):
        pg.get_pixmap(matrix=fitz.Matrix(1.1, 1.1)).save(str(Path(out) / f"{Path(f).stem}_p{i + 1}.png"))
    d.close()
    return n


def main():
    mode, out = sys.argv[1], Path(sys.argv[2])
    files = [x for x in sys.argv[3:] if not x.startswith("--")]
    out.mkdir(parents=True, exist_ok=True)
    tong_loi = 0
    with sync_playwright() as p:
        b = p.chromium.launch(channel="msedge")
        page = b.new_page()
        errs = []
        page.on("pageerror", lambda ex: errs.append(str(ex)))
        for f in files:
            errs.clear()
            if mode == "deck":
                n, loi = kiem_deck(page, f, out, shots="--no-shots" not in sys.argv)
                print(f"{Path(f).name}: {n} slide, {len(loi)} cảnh báo tràn" + (f", LỖI JS: {errs}" if errs else ""))
                for x in loi:
                    print("   ", x)
                tong_loi += len(loi) + len(errs)
            else:
                n = kiem_phieu(page, f, out)
                tt = "ĐẠT" if n <= 2 else "QUÁ 2 TRANG"
                print(f"{Path(f).name}: {n} trang A4 – {tt}" + (f", LỖI JS: {errs}" if errs else ""))
                tong_loi += (n > 2) + len(errs)
        b.close()
    print("TỔNG CẢNH BÁO:", tong_loi)


if __name__ == "__main__":
    main()
