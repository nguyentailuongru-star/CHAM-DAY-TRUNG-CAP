# -*- coding: utf-8 -*-
"""Sinh index.html (mục lục chung) cho bộ bài giảng trung cấp. Tự bật liên kết cho bài giảng / phiếu đã có."""
import html
import re

from cau_hinh import ROOT, PHAN_BO, phan_bo_txt, TEN_CHUONG

ICON = {1: ("#ea580c", "🧭"), 2: ("#0284c7", "🔎"), 3: ("#7c3aed", "🎨"), 4: ("#dc2626", "🛡️"), 5: ("#0f766e", "🗂️")}
CHIPS = {1: ["Năng lực số", "Khung năng lực số", "Chuyển đổi số", "Dịch vụ công trực tuyến"],
         2: ["Tìm kiếm, CRAAP", "Lưu trữ, sao lưu 3-2-1", "Chia sẻ đúng quyền", "Ứng xử trên mạng"],
         3: ["Nội dung số, 3S", "Bản quyền, giấy phép", "Xử lý sự cố", "Chọn công cụ"],
         4: ["AI có trách nhiệm", "Deepfake, lừa đảo", "Mật khẩu, MFA", "Dữ liệu cá nhân"],
         5: ["Word: NĐ 30/2020", "Excel: hàm cơ bản", "PowerPoint", "Bảo mật, PDF"]}
CH = [(n, ICON[n][0], ICON[n][1], TEN_CHUONG[n], phan_bo_txt(n), CHIPS[n]) for n in PHAN_BO]

CSS = (ROOT / "cong-cu" / "index_style.css").read_text(encoding="utf-8")


def ten_phieu(f):
    t = re.search(r"<title>(.*?)</title>", f.read_text(encoding="utf-8")).group(1)
    return html.unescape(t).split(" · ")[0]


cards = []
for n, acc, ic, ten, meta, chips in CH:
    bg = sorted((ROOT / f"chuong-{n}" / "bai-giang").glob("Chuong_*.html"))
    ph = sorted((ROOT / f"chuong-{n}" / "thuc-hanh").glob("*.html"), key=lambda f: [f.name.startswith("BTL")] + [int(x) if x.isdigit() else x for x in re.split(r"(\d+)", f.name)])
    href = bg[0].relative_to(ROOT).as_posix() if bg else ""
    thumb = f'<div class="thumb"><span>Chương {n}</span><b>{n:02d}</b><i>{ic}</i></div>'
    h2 = f'<a href="{href}">{html.escape(ten)}</a>' if href else html.escape(ten)
    links = "".join(f'<a href="{f.relative_to(ROOT).as_posix()}">{html.escape(ten_phieu(f))}</a>' for f in ph)
    state = "" if href else '<span class="state">Đang soạn</span>'
    lk = f'<div class="ph"><small>Phiếu:</small>{links}</div>' if links else ""
    main = (f'<a class="tlink" href="{href}">{thumb}</a>' if href else thumb)
    cards.append(f'<div class="course{"" if href else " soon"}" style="--accent:{acc}">{main}<div class="body"><h2>{h2}</h2><div class="meta">{meta}</div>'
                 f'<div class="chips">{"".join(f"<span>{html.escape(c)}</span>" for c in chips)}</div>{lk}{state}</div></div>')

doc = f"""<!doctype html>
<html lang="vi"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>Tin học trung cấp · Bài giảng</title>
<meta name="description" content="Bài giảng môn Tin học trình độ trung cấp, ngành PCCC và CNCH – 5 chương, 57 giờ.">
<link rel="preconnect" href="https://fonts.googleapis.com"><link href="https://fonts.googleapis.com/css2?family=Be+Vietnam+Pro:wght@400;500;600;700;800&display=swap" rel="stylesheet">
<style>{CSS}</style></head><body>
<header><div class="wrap top"><span class="brand"><i>💻</i>TIN HỌC TRUNG CẤP · PCCC &amp; CNCH</span><a class="edit" href="editor.php">✎ Sửa bài giảng</a></div></header>
<main class="wrap">
<section class="hero"><p class="k">MÔN TIN HỌC · TRUNG CẤP · 2 TÍN CHỈ · 57 GIỜ · 5 CHƯƠNG</p><h1>Tin học<br>cho ngành Phòng cháy, chữa cháy và Cứu nạn, cứu hộ</h1>
<p class="sub">Năng lực số và chuyển đổi số; khai thác thông tin, giao tiếp, hợp tác; sáng tạo nội dung số; AI và an toàn thông tin; tin học văn phòng. Mọi số liệu, tình huống trong bài là giả định, dùng để luyện tập.</p>
<div class="pipe"><span>🧭 Năng lực số</span><span>🔎 Nguồn tin cậy</span><span>🎨 Nội dung số</span><span>🛡️ An toàn</span><span>🗂️ Văn phòng</span></div></section>
<div class="list">
{chr(10).join(cards)}
</div>
<footer>Khoa 2 · Học viện Phòng cháy, chữa cháy và Cứu nạn, cứu hộ · Mã môn TC.K2.01TH · Tổng: LT 9 · TH 26 · BTL 18 · KT 4 = 57 giờ.</footer>
</main></body></html>
"""
(ROOT / "index.html").write_text(doc, encoding="utf-8")
print("index.html:", sum(1 for c in cards if "soon" not in c), "chương đã có bài giảng")
