# -*- coding: utf-8 -*-
"""Thư viện sinh bài giảng HTML (dạng slide) và phiếu HTML (dạng trang in A4)
theo đúng định dạng app_bai_giang_cds_pccc_cnch. CSS/JS lấy nguyên từ tệp tham chiếu."""
import html
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
REF = ROOT / "app_bai_giang_cds_pccc_cnch" / "Chuong_1_Tong_quan_chuyen_doi_so_PCCC_CNCH.html"
MAU = Path(__file__).resolve().parent / "mau"
if REF.exists():
    _ref = REF.read_text(encoding="utf-8")
    CSS = _ref[_ref.index("<style>") + 7:_ref.index("</style>")]
    JS = _ref[_ref.index("<script>") + 8:_ref.rindex("</script>")]
else:  # thư mục tham chiếu đã chuyển đi: dùng bản chép nguyên khối lưu trong cong-cu/mau/
    CSS = (MAU / "tham_chieu.css").read_text(encoding="utf-8")
    JS = (MAU / "tham_chieu.js").read_text(encoding="utf-8")

CSS_THEM = """
/* bổ sung cho môn Tin học trung cấp */
code,kbd,pre,.code,.cmd,.kq{font-variant-ligatures:none;font-feature-settings:"liga" 0,"calt" 0}
pre.code,pre.cmd,pre.code *,pre.cmd *{font-variant-ligatures:none!important;font-feature-settings:"liga" 0,"calt" 0!important}
/* màn chiếu: chữ và vùng nội dung lớn dần theo khung hình (giữ tỉ lệ giữa 1366x768 và 1920x1080) */
body{font-size:clamp(14px,min(1.5vw,2.6vh),28px)}
#st{max-width:min(94vw,170vh)}
@media (min-width:901px){.quizzes{grid-template-columns:repeat(2,minmax(0,1fr));gap:12px}}
.quiz{padding:.6em .9em}.quiz .q{margin:0 0 .3em}.quiz .opts{gap:5px}.quiz .opts li{padding:.22em .8em}
.ph{border:2px dashed var(--mu);border-radius:14px;padding:.8em 1em;margin:.6em 0;color:var(--mu);text-align:center;background:color-mix(in srgb,var(--a) 4%,var(--card))}
.ph:before{content:"📷 ẢNH: ";font-weight:700}
.hr{display:inline-block;font-size:.78em;font-weight:700;color:var(--a);border:1px solid var(--a);border-radius:99px;padding:.05em .7em;margin-left:.4em;vertical-align:middle}
.gd{font-weight:800;color:var(--warnb)}
.small{font-size:.86em}
.cmp-row .m{font-family:inherit}
.card.bad{border-left-color:var(--warnb)}.card.bad h2{color:var(--warnb)}.card.good{border-left-color:var(--okb)}.card.good h2{color:var(--okb)}
.kq{font-family:"JetBrains Mono",ui-monospace,Consolas,monospace;background:var(--code);color:var(--codefg);border-radius:10px;padding:.5em .9em;white-space:pre;overflow-x:auto;font-size:.8em;margin:.4em 0}
"""

ICON_SHIELD = ('<svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="2" '
               'stroke-linejoin="round" aria-hidden="true"><rect x="3" y="4" width="18" height="12" rx="2"/>'
               '<path d="M8 20h8M12 16v4"/></svg>')

NAV = ('<nav><a class="home-link" href="{home}" title="Về mục lục bài giảng" aria-label="Về trang mục lục"><svg viewBox="0 0 24 24" aria-hidden="true">'
       '<path d="m3 10 9-7 9 7v10H3Z M9 20v-7h6v7"/></svg><span>Mục lục</span></a><button onclick="g(-1)" aria-label="Slide trước" title="Slide trước">‹ '
       '<span class="nav-label">Trước</span></button><span><select id="sel" aria-label="Chuyển nhanh tới slide" onchange="go(+this.value)"></select>'
       '<b id="n" class="mu" style="font-weight:600"></b></span><span><button onclick="fs()" title="Toàn màn hình (F)">⛶</button> '
       '<button class="p" onclick="g(1)" aria-label="Slide tiếp theo" title="Slide tiếp theo"><span class="nav-label">Sau</span> ›</button></span></nav>')

e = html.escape


# ------------------------------------------------------------------ thành phần
def _md(s):
    """**đậm**, `mã`, [[phím]] trong chuỗi ngắn (đã an toàn HTML do người soạn viết)."""
    s = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", s)
    s = re.sub(r"`(.+?)`", lambda m: "<code>" + e(m.group(1)) + "</code>", s)
    s = re.sub(r"\[\[(.+?)\]\]", r"<kbd>\1</kbd>", s)
    return s


def goals(items):
    return '<div class="goals">' + "".join(f'<div style="--k:{k}"><em>{k + 1}</em><span>{_md(t)}</span></div>' for k, t in enumerate(items)) + "</div>"


def tiles(items):
    return '<div class="tiles">' + "".join(
        f'<div style="--k:{k}"><i aria-hidden="true">{i}</i><b>{_md(t)}</b><p>{_md(p)}</p></div>' for k, (i, t, p) in enumerate(items)) + "</div>"


def flow(items):
    return f'<div class="flow" style="--n:{len(items)}">' + "".join(
        f'<div class="st" style="--k:{k}"><i aria-hidden="true">{i}</i><b>{_md(t)}</b><small>{_md(s)}</small></div>' for k, (i, t, s) in enumerate(items)) + "</div>"


def cmp(left, right, rows):
    h = f'<div class="cmp"><div class="cmp-h"><div class="l">{left}</div><div class="m"></div><div class="r">{right}</div></div>'
    return h + "".join(f'<div class="cmp-row" style="--k:{k}"><div class="l">{_md(a)}</div><div class="m">{_md(m)}</div><div class="r">{_md(b)}</div></div>'
                       for k, (a, m, b) in enumerate(rows)) + "</div>"


def stats(items):
    return '<div class="stats">' + "".join(f'<div style="--k:{k}"><b>{n}</b><span>{u}</span><small>{_md(s)}</small></div>' for k, (n, u, s) in enumerate(items)) + "</div>"


def tbl(header, rows):
    th = "".join(f"<th>{_md(h)}</th>" for h in header)
    tr = "".join("<tr>" + "".join(f"<td>{_md(str(c))}</td>" for c in r) + "</tr>" for r in rows)
    return f'<div class="tw"><table class="t"><thead><tr>{th}</tr></thead><tbody>{tr}</tbody></table></div>'


def tl(items):
    """Dòng thời gian: items = (mốc, tiêu đề, mô tả, là_mốc_PCCC)"""
    out = '<ol class="tl">'
    for k, (t, b, s, c) in enumerate(items):
        cls = ' class="pccc"' if c else ""
        out += f'<li{cls} style="--k:{k}"><time>{t}</time><div><b>{_md(b)}</b><span>{_md(s)}</span></div></li>'
    return out + "</ol>"


def ladder(items):
    return '<div class="ladder">' + "".join(f"<div><em>{a}</em><span>{_md(b)}</span></div>" for a, b in items) + "</div>"


def box(kind, text):
    return f'<div class="{kind}">{_md(text)}</div>'


tip = lambda t: box("tip", t)
warn = lambda t: box("warn", t)
ok = lambda t: box("ok", t)


def note(title, text):
    return f'<div class="note"><b>{_md(title)}</b><p>{_md(text)}</p></div>'


def card(title, inner, kind=""):
    """kind: "" | "bad" (viền đỏ) | "good" (viền xanh lá)"""
    return f'<div class="card {kind}"><h2>{_md(title)}</h2>{inner}</div>'


def ul(items):
    return "<ul>" + "".join(f"<li>{_md(i)}</li>" for i in items) + "</ul>"


def ol(items):
    return "<ol>" + "".join(f"<li>{_md(i)}</li>" for i in items) + "</ol>"


def grid2(*cards):
    return '<div class="grid2">' + "".join(cards) + "</div>"


def side(left, right):
    return f'<div class="side"><div>{left}</div><div>{right}</div></div>'


def p(text):
    return f"<p>{_md(text)}</p>"


def code(label, text):
    return f'<pre class="code" data-label="{e(label)}">{e(text)}</pre>'


def kq(text):
    return f'<div class="kq">{e(text)}</div>'


def cmd(text):
    """Dòng lệnh AutoCAD: dòng bắt đầu bằng 'Command:' tô màu lệnh."""
    out = []
    for line in text.split("\n"):
        line = e(line)
        line = re.sub(r"^(Command:)\s*(\S+)", r'<span class="o">\1</span> <span class="k">\2</span>', line)
        line = re.sub(r"(\s//.*)$", r'<span class="c">\1</span>', line)
        out.append(line)
    return '<pre class="cmd">' + "\n".join(out) + "</pre>"


def ph(desc):
    return f'<div class="ph">{e(desc)}</div>'


def ill(svg, label):
    return f'<figure class="ill" role="img" aria-label="{e(label)}">{svg}</figure>'


def quiz(items):
    out = '<div class="quizzes">'
    for q, opts, right, exp in items:
        lis = "".join(f'<li data-ok="{1 if k == right else 0}">{_md(o)}</li>' for k, o in enumerate(opts))
        out += f'<div class="quiz"><p class="q">{_md(q)}</p><ol class="opts">{lis}</ol><p class="qz-exp">{_md(exp)}</p></div>'
    return out + "</div>"


def summ(items, big=True):
    return f'<div class="sum{" big" if big else ""}">' + "".join(
        f'<div data-s="{(k % 4) + 1}" style="--k:{k}"><b>{_md(t)}</b><p>{_md(x)}</p></div>' for k, (t, x) in enumerate(items)) + "</div>"


# ------------------------------------------------------------------ slide và bộ slide
class Slide:
    def __init__(self, title, body, s=None, sec=None, minutes=0, say="", ask="", badge=None, h1=True):
        if s is None:  # màu nhấn theo mục: x.1 -> 1, x.2 -> 2, ...
            m = re.match(r"^\d+\.(\d+)", sec or "")
            s = str((int(m.group(1)) - 1) % 4 + 1) if m else "1"
        self.title, self.body, self.s, self.sec = title, body, s, sec
        self.minutes, self.say, self.ask, self.badge, self.h1 = minutes, say, ask, badge, h1

    def html(self, first=False):
        attrs = f'class="sl" data-s="{self.s}"' + (f' data-sec="{e(self.sec)}"' if self.sec else "") + f' data-t="{e(self.title)}"'
        if not first:
            attrs += " hidden"
        badge = f'<span class="badge">{e(self.badge)}</span>' if self.badge else ""
        head = f"<h1>{_md(self.title)}</h1>" if self.h1 else ""
        return f"<section {attrs}>\n{badge}{head}{self.body}\n</section>"


def cover(n, accent, line1, line2, chips, label="TIN HỌC · TRUNG CẤP PCCC &amp; CNCH"):
    body = (f'<div class="cover" style="--cover-accent:{accent}"><div class="cover-top"><div class="cover-brand"><span class="cover-mark">{ICON_SHIELD}</span>'
            f'<span>{label}</span></div><span class="cover-chapter">CHƯƠNG {n}</span></div>'
            f'<span class="cover-number" aria-hidden="true">{n:02d}</span>'
            f'<div class="cover-main"><h1>{e(line1)}<span>{e(line2)}</span></h1></div>'
            f'<div class="chips">' + "".join(f"<span>{e(c)}</span>" for c in chips) + "</div></div>")
    return Slide("Bìa", body, s="0", h1=False)


def deck(path, page_title, slides, home="../../index.html"):
    sec_html = "\n".join(s.html(first=(k == 0)) for k, s in enumerate(slides))
    doc = (f'<!DOCTYPE html><html lang="vi"><head><meta charset="utf-8">\n'
           f'<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">\n'
           f"<title>{e(page_title)}</title>\n"
           '<link rel="preconnect" href="https://fonts.googleapis.com">\n'
           '<link href="https://fonts.googleapis.com/css2?family=Be+Vietnam+Pro:wght@400;500;600;700;800&family=JetBrains+Mono:wght@400;500;700&display=swap" rel="stylesheet">\n'
           f"<style>{CSS}{CSS_THEM}</style></head><body>\n<div id=\"bar\"><i></i></div>\n<div id=\"st\">\n{sec_html}\n</div>\n"
           f"{NAV.format(home=home)}\n<script>{JS}</script></body></html>")
    Path(path).parent.mkdir(parents=True, exist_ok=True)
    Path(path).write_text(doc, encoding="utf-8")
    return path


# ------------------------------------------------------------------ phiếu (trang in A4)
CSS_PHIEU = """
code,kbd,pre{font-variant-ligatures:none;font-feature-settings:"liga" 0,"calt" 0}
:root{--bg:#f4f6fb;--card:#fff;--fg:#1b2133;--mu:#5b6482;--bd:#dfe4ef;--a:#2f6bff;--a2:#00b8d9;--tip:#fff7e0;--tipb:#f2b705;--warn:#fdecec;--warnb:#e5484d;--ok:#e8f8f0;--okb:#12a36b;--code:#0f1530;--codefg:#e6eaff}
@media (prefers-color-scheme:dark){:root{--bg:#0e1220;--card:#171d31;--fg:#e9ecf6;--mu:#97a0bd;--bd:#252d47;--tip:#2a2615;--warn:#2d1719;--ok:#10281f}}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);font:16px/1.55 "Be Vietnam Pro",system-ui,"Segoe UI",Arial,sans-serif}
.top{display:flex;justify-content:space-between;align-items:center;gap:10px;max-width:960px;margin:0 auto;padding:12px 18px}
.top a,.top button{font:600 14px "Be Vietnam Pro",system-ui,sans-serif;color:var(--fg);background:var(--card);border:1px solid var(--bd);border-radius:10px;padding:7px 14px;text-decoration:none;cursor:pointer}
.pg{max-width:960px;margin:0 auto 40px;background:var(--card);border:1px solid var(--bd);border-radius:18px;padding:26px 34px;box-shadow:0 8px 30px rgba(30,50,110,.08)}
.hd{border-bottom:3px solid var(--a);padding-bottom:10px;margin-bottom:6px}
.hd .k{font-size:12.5px;font-weight:700;letter-spacing:.12em;color:var(--a);text-transform:uppercase}
.hd h1{margin:2px 0 6px;font-size:25px;line-height:1.25}
.meta{display:flex;flex-wrap:wrap;gap:6px 14px;font-size:14px;color:var(--mu)}.meta b{color:var(--fg)}
h2{font-size:17px;margin:14px 0 4px;display:flex;align-items:center;gap:8px;color:var(--a)}
h2 i{font-style:normal;display:inline-grid;place-items:center;width:24px;height:24px;border-radius:7px;background:linear-gradient(135deg,var(--a),var(--a2));color:#fff;font-size:13px}
p{margin:4px 0}ul,ol{margin:4px 0;padding-left:22px}li{margin:2px 0}
ol.bc>li{margin:5px 0}ol.bc>li>b:first-child{color:var(--fg)}
code{font-family:"JetBrains Mono",Consolas,monospace;background:color-mix(in srgb,var(--a) 10%,transparent);padding:0 .3em;border-radius:5px;font-size:.9em}
kbd{font:600 .82em Consolas,monospace;border:1px solid var(--bd);border-bottom-width:3px;border-radius:5px;padding:0 .35em;background:var(--card)}
pre{background:var(--code);color:var(--codefg);border-radius:10px;padding:8px 12px;overflow-x:auto;font:13px/1.5 "JetBrains Mono",Consolas,monospace;margin:5px 0}
pre,pre *,code{font-variant-ligatures:none;font-feature-settings:"liga" 0,"calt" 0}
.ph{display:inline-block;border:1.5px dashed var(--mu);border-radius:8px;padding:1px 8px;color:var(--mu);font-size:.9em;margin:2px 0}
.ph:before{content:"📷 ẢNH: ";font-weight:700}
table{border-collapse:collapse;width:100%;font-size:14px;margin:4px 0}
th{background:color-mix(in srgb,var(--a) 14%,var(--card));text-align:left;padding:5px 8px;border:1px solid var(--bd)}
td{padding:4px 8px;border:1px solid var(--bd);vertical-align:top}
td.d,th.d{text-align:center;width:70px}
.tip,.warn,.ok{border-left:4px solid var(--tipb);background:var(--tip);border-radius:8px;padding:4px 10px;margin:6px 0;font-size:.95em}
.warn{background:var(--warn);border-color:var(--warnb)}.ok{background:var(--ok);border-color:var(--okb)}
.tip:before{content:"💡 "}.warn:before{content:"⚠️ "}.ok:before{content:"✅ "}
ul.chk{list-style:none;padding-left:4px}ul.chk li:before{content:"☐ ";font-size:1.05em}
.cols2{display:grid;grid-template-columns:1fr 1fr;gap:4px 20px}
@media (max-width:700px){.pg{padding:18px}.cols2{grid-template-columns:1fr}}
@page{size:A4;margin:12mm 13mm}
@media print{body{background:#fff;font-size:10.3pt;line-height:1.38}.top{display:none}.pg{border:0;box-shadow:none;padding:0;margin:0;max-width:none}
 h2{font-size:11.5pt;margin:7px 0 2px;break-after:avoid}.hd h1{font-size:15pt}table{font-size:9.5pt}tr{break-inside:avoid}pre{font-size:8.5pt;white-space:pre-wrap}
 :root{--bg:#fff;--card:#fff;--fg:#111;--mu:#555;--bd:#bbb}}
"""

MUC = ["Mục tiêu", "Thời gian", "Tệp đầu vào", "Các bước", "Yêu cầu nâng cao", "Sản phẩm nộp", "Tự kiểm tra", "Tiêu chí chấm (10 điểm)"]


def _step(s):
    s = _md(s)
    return re.sub(r"\[ẢNH: ([^\]]+)\]", r'<span class="ph">\1</span>', s)


def phieu(path, ma, ten, chuong, gio, hinh_thuc, muc_tieu, thoi_gian, tep, buoc, nang_cao, san_pham, tu_kiem, tieu_chi,
          accent="#2f6bff", loai="Phiếu thực hành", extra_top="", home="../../index.html"):
    """buoc: list of (tiêu đề, [thao tác] | chuỗi html thô bắt đầu bằng '<'); tieu_chi: list of (tiêu chí, điểm)"""
    assert abs(sum(d for _, d in tieu_chi) - 10) < 1e-9, f"{ma}: tổng điểm phải là 10"
    sec = []
    sec.append(ul(muc_tieu))
    sec.append(p(thoi_gian))
    tep = [re.sub(r"`(tep-mau/[^`]+)`", lambda m: f'<a href="../{e(m.group(1))}" download><code>⬇ {e(m.group(1))}</code></a>', x) for x in (tep or [])]
    sec.append(ul(tep) if tep else p("Không có tệp đầu vào."))
    bc = "<ol class=\"bc\">"
    for t, subs in buoc:
        inner = subs if isinstance(subs, str) else ("<ul>" + "".join(f"<li>{_step(x)}</li>" for x in subs) + "</ul>" if subs else "")
        bc += f"<li><b>{_step(t)}</b>{inner}</li>"
    bc += "</ol>"
    sec.append(bc)
    sec.append(ul(nang_cao))
    sec.append(ul(san_pham))
    sec.append('<ul class="chk">' + "".join(f"<li>{_md(x)}</li>" for x in tu_kiem) + "</ul>")
    rows = "".join(f'<tr><td>{_md(t)}</td><td class="d">{str(d).replace(".", ",")}</td></tr>' for t, d in tieu_chi)
    sec.append(f'<table><thead><tr><th>Tiêu chí</th><th class="d">Điểm</th></tr></thead><tbody>{rows}'
               f'<tr><th>Tổng</th><th class="d">10</th></tr></tbody></table>')
    body = "".join(f"<h2><i>{k + 1}</i>{MUC[k]}</h2>{s}" for k, s in enumerate(sec))
    doc = (f'<!DOCTYPE html><html lang="vi"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">'
           f"<title>{e(ma)} · {e(ten)}</title>"
           '<link rel="preconnect" href="https://fonts.googleapis.com"><link href="https://fonts.googleapis.com/css2?family=Be+Vietnam+Pro:wght@400;500;600;700;800&family=JetBrains+Mono:wght@400;500&display=swap" rel="stylesheet">'
           f"<style>{CSS_PHIEU}:root{{--a:{accent}}}</style></head><body>"
           f'<div class="top"><a href="{home}">⌂ Mục lục</a><button onclick="print()">🖨 In phiếu</button></div>'
           f'<main class="pg"><div class="hd"><div class="k">{e(loai)} · {e(chuong)}</div><h1>{e(ma)}. {e(ten)}</h1>'
           f'<div class="meta"><span>Thời lượng: <b>{e(gio)}</b></span><span>Hình thức: <b>{e(hinh_thuc)}</b></span>'
           f'<span>Họ tên: ........................................</span><span>Mã HV: ..................</span></div></div>{extra_top}{body}</main></body></html>')
    Path(path).parent.mkdir(parents=True, exist_ok=True)
    Path(path).write_text(doc, encoding="utf-8")
    return path
