#!/usr/bin/env python3
"""
build_report.py - Doc cac file Excel bao cao, dung trang web (form mau Dai Dung) doc duoc tren dien thoai.

    python build_report.py                 # doc *.xlsx o thu muc hien tai (va data/), ghi index.html + assets/
    python build_report.py <vao> <ra>

Quy tac: chi lay sheet DANG HIEN co khai bao vung in (Print Area) = cac trang bao cao that.
Sheet an va sheet du lieu tho (khong co vung in) bi bo qua. Doi SHOW_DATA_SHEETS = True neu muon lay ca.
"""
import sys, os, re, glob, json, zipfile, datetime as dt
import xml.etree.ElementTree as ET
from html import escape as esc
import openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from xlrender import Theme, load_dxfs, parse_area, M, R, q, rels_of
from xlsheet import render_sheet

# ---------------- CAU HINH ----------------
COMPANY = "CÔNG TY CỔ PHẦN CƠ KHÍ XÂY DỰNG THƯƠNG MẠI ĐẠI DŨNG"
ADDRESS = "123 Bạch Đằng, Phường Tân Sơn Hòa, TP. Hồ Chí Minh, Việt Nam<br>Phone: +84 28 3868 1689 &nbsp;&nbsp; Web: www.daidung.com"
DEPT = "PHÒNG KẾ HOẠCH DỰ ÁN TRUNG TÂM"
PROJECT = "DỰ ÁN: 10626-051_SVĐ VINFAST TRỐNG ĐỒNG"
TAB_NAMES = {"00": "Tổng quan", "01": "Thiết bị cẩu", "02": "Nhân lực", "03": "Lắp dựng",
             "04": "Nghiệm thu bu lông", "05": "Kích rút", "06": "Chân PIN"}
# Tieu de day du hien tren thanh do o trang tong the (sua tuy y)
TITLES = {"00": "Tổng quan", "01": "Theo dõi thiết bị cẩu chính theo biện pháp thi công",
          "02": "Nhân lực thi công (ca ngày / ca đêm)", "03": "Khối lượng lắp dựng kết cấu thép (tấn)",
          "04": "Nghiệm thu siết lực bulong theo 2 tuần",
          "05": "Theo dõi huy động thiết bị kích rút, bơm, cáp dự ứng lực (Freyssinet) – đánh giá mốc lifting",
          "06": "Hoàn thành chân PIN, support & dàn đuôi main truss"}
SHOW_DATA_SHEETS = False     # True = lay ca sheet hien nhung khong co vung in (du lieu tho)
MAX_CELLS = 40000            # bo qua sheet qua lon
SKIP_SHEETS = []             # ten sheet muon bo them, vd ["Capnhat tuan"]
# Chi lay cac sheet nay trong tung file (so dau ten file -> danh sach sheet). Khong co trong danh sach = lay mac dinh.
# Ten sheet khong can go dung dau/hoa thuong (vd "Dashboard" van khop "DASBOARD").
SELECT = {
    "00": ["Bìa", "Dashboard"],
    "01": ["01. Xe cau"],
    "02": ["02. Nhan luc"],
    "03": ["03. Lap dung", "Hinh"],
    "04": ["Dashboard"],
    "05": ["Dashboard"],
    "06": ["06. Chan pin"],
}
# -------------------------------------------

HERE = os.path.dirname(os.path.abspath(__file__))
NSM = {"m": M}


def sheet_list(z):
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    rel = rels_of(z, "xl/workbook.xml")
    pa = {}
    for d in wb.iter(q(M, "definedName")):
        if d.get("name") == "_xlnm.Print_Area" and d.get("localSheetId") is not None:
            pa[int(d.get("localSheetId"))] = d.text
    out = []
    for i, s in enumerate(wb.find(q(M, "sheets"))):
        t = rel[s.get(q(R, "id"))][1]
        out.append(dict(name=s.get("name"), state=s.get("state", "visible"), part=t, area=parse_area(pa.get(i))))
    return out


def norm(t):
    import unicodedata
    t = unicodedata.normalize("NFD", t.replace("đ", "d").replace("Đ", "D"))
    t = "".join(c for c in t if unicodedata.category(c) != "Mn")
    return re.sub(r"[^a-z0-9]", "", t.lower())


def pick_sheets(allsheets, wanted):
    """Chon sheet theo danh sach ten (khong phan biet dau/hoa thuong, cho phep sai chinh ta nhe)."""
    import difflib
    vis = [s for s in allsheets if s["state"] == "visible"]
    out = []
    for w in wanted:
        nw = norm(w)
        hit = next((s for s in vis if norm(s["name"]) == nw), None)
        if not hit:
            best = max(vis, key=lambda s: difflib.SequenceMatcher(None, nw, norm(s["name"])).ratio(), default=None)
            if best and difflib.SequenceMatcher(None, nw, norm(best["name"])).ratio() >= 0.8:
                hit = best
        if hit and hit not in out:
            out.append(hit)
        elif not hit:
            print("   ! khong thay sheet dang hien:", w)
    return out


def find_text(vals, pat):
    for (r, c), v in sorted(vals.items()):
        if isinstance(v, str) and re.search(pat, v):
            return r, c, v
    return None


def make_page(mode, tabs, sections, css, logo, report_date, now, L):
    allm = mode == "all"
    tabhtml = "".join(f'<button class="tab{" on" if i == 0 else ""}" data-n="{nn}" data-l="{esc(lb)}"><span class="ic">{ic}</span>{esc(lb)}</button>'
                      for i, (nn, lb, ic) in enumerate(tabs))
    panels = []
    for nn, lb, subs, sh in sections:
        if allm:
            cards = "".join(
                (f'<div class="subttl">{esc(sn)}</div>' if len(subs) > 1 else "") + h.replace("{HID}", "")
                for sn, h in zip(subs, sh))
            panels.append(f'<section class="panel" id="p{nn}"><div class="secband"><span>{nn}</span><b>{esc(TITLES.get("%02d" % (int(nn) - 1), lb))}</b>'
                          f'<a href="chi-tiet.html#t{nn}">Xem chi tiết ›</a></div><div class="stage">{cards}</div></section>')
        else:
            subbtn = "".join(f'<button data-k="{i}" class="{"on" if i == 0 else ""}">{esc(s)}</button>' for i, s in enumerate(subs))
            cards = "".join(h.replace("{HID}", "" if i == 0 else " hidden") for i, h in enumerate(sh))
            panels.append(f'<section class="panel" id="p{nn}"><div class="tools"><div class="sub">{subbtn}</div><div class="zoom"><span>🔍</span><button data-z="fit" class="on">Vừa khít</button><button data-z="1">100%</button><button data-z="1.6">160%</button></div></div>'
                          f'<div class="stage">{cards}</div></section>')
    if allm:
        nav = '<a class="navlink" href="chi-tiet.html">📑 Xem chi tiết theo từng mục</a>'
        title0 = "BÁO CÁO TỔNG THỂ"
        zoombar = '<div class="tools allz"><div class="zoom"><span>🔍</span><button data-z="fit" class="on">Vừa khít</button><button data-z="1">100%</button><button data-z="1.6">160%</button></div></div>'
    else:
        nav = '<a class="navlink" href="index.html">📊 Xem tổng thể 1 trang</a>'
        title0 = "BÁO CÁO TỔNG QUAN"
        zoombar = ""
    extra = ".stage{overflow-x:auto}.holder{will-change:transform}.navlink{color:#fff;font-weight:700;font-size:13.5px;text-decoration:none;background:rgba(255,255,255,.16);border:1px solid rgba(255,255,255,.35);border-radius:8px;padding:3px 10px;margin-right:8px;white-space:nowrap;display:flex;align-items:center}.secband{background:linear-gradient(90deg,#8c0010,#c00018);color:#fff;font-weight:700;font-size:17px;padding:7px 16px;margin:18px 0 10px;display:flex;align-items:center;gap:10px}.secband b{font-weight:700;color:#fff;text-transform:none;font-size:16px;line-height:1.25}.secband span{flex:none;background:#f6cf4a;color:#8c0010;border-radius:50%;width:26px;height:26px;display:inline-flex;align-items:center;justify-content:center;font-size:14px}.secband a{margin-left:auto;color:#ffe680;font-size:13px;text-decoration:none}.subttl{font-weight:700;color:#8c0010;margin:12px 0 6px;font-size:14px}.stage .sheet{margin-bottom:14px}.allz{padding:6px 16px;justify-content:flex-end}.panel{scroll-margin-top:var(--sh,150px)}"
    html = f"""<!DOCTYPE html><html lang="vi"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover"><title>Báo cáo điều hành – {esc(PROJECT.replace('DỰ ÁN: ',''))}</title><style>
{css}
</style><style>{extra}</style></head><body>
<div class="hdr">
  <img alt="Đại Dũng" src="assets/{logo or 'logo.png'}">
  <div class="co">
    <h1>{COMPANY}</h1>
    <p>{ADDRESS}</p>
  </div>
  <div class="rt"><b>{DEPT}</b><span class="pill dd" id="dataDate">Ngày báo cáo: {esc(report_date or now.strftime('%d/%m/%Y'))}</span></div>
</div>
<div class="sticky" id="stk"><div class="bar"><div class="ttl"><div class="rpt" id="rpt">{title0}</div><h2>{esc(PROJECT)}</h2></div><div class="cd" id="cd" style="display:none"></div></div>
<div class="tabs"><div class="list">{tabhtml}</div><div class="menuWrap">{nav}<button class="menuBtn" id="pdf">🖶 Xuất PDF</button></div></div></div>
{zoombar}
{"".join(panels)}
<script>(function(){{
var ALL={'true' if allm else 'false'};
var tabs=document.querySelectorAll('.tab'),cur='01',Z='fit';
var stk=document.getElementById('stk');
function fitOne(sh){{var w=+sh.dataset.w,h=+sh.dataset.h;var av=document.documentElement.clientWidth-32;var s=Z==='fit'?Math.min(1.6,av/w):+Z;var c=sh.querySelector('.card'),hd=sh.querySelector('.holder');hd.style.transform='scale('+s+')';c.style.width=Math.round(w*s)+'px';c.style.height=Math.round(h*s)+'px'}}
function fit(){{if(stk)document.documentElement.style.setProperty('--sh',(stk.offsetHeight+6)+'px');if(ALL){{document.querySelectorAll('.sheet').forEach(fitOne);return}}var p=document.getElementById('p'+cur);if(!p)return;var sh=p.querySelector('.sheet:not([hidden])');if(sh)fitOne(sh)}}
function mark(n){{cur=n;tabs.forEach(function(b){{b.classList.toggle('on',b.dataset.n===n);if(!ALL&&b.dataset.n===n){{var r=document.getElementById('rpt');if(r)r.textContent=n==='01'?'BÁO CÁO TỔNG QUAN':'BÁO CÁO '+b.dataset.l.toUpperCase()}}}})}}
function show(n){{mark(n);if(ALL){{var e=document.getElementById('p'+n);if(e)e.scrollIntoView({{behavior:'smooth'}});return}}document.querySelectorAll('.panel').forEach(function(p){{p.hidden=p.id!=='p'+n}});fit()}}
tabs.forEach(function(b){{b.onclick=function(){{show(b.dataset.n);if(!ALL)try{{history.replaceState(null,'','#t'+b.dataset.n)}}catch(e){{}}}}}});
document.querySelectorAll('.sub button').forEach(function(b){{b.onclick=function(){{var p=b.closest('.panel');p.querySelectorAll('.sub button').forEach(function(x){{x.classList.toggle('on',x===b)}});p.querySelectorAll('.sheet').forEach(function(s){{s.hidden=s.dataset.k!==b.dataset.k}});fit();try{{history.replaceState(null,'','#t'+cur+(b.dataset.k==='0'?'':'-'+b.dataset.k))}}catch(e){{}}}}}});
document.querySelectorAll('.zoom button').forEach(function(b){{b.onclick=function(){{Z=b.dataset.z;document.querySelectorAll('.zoom button').forEach(function(x){{x.classList.toggle('on',x.dataset.z===Z)}});fit()}}}});
var pdf=document.getElementById('pdf');if(pdf)pdf.onclick=function(){{window.print()}};
window.addEventListener('resize',fit);
if(ALL){{mark('01');fit();var ps=document.querySelectorAll('.panel');window.addEventListener('scroll',function(){{var y=stk.offsetHeight+40,best=null;ps.forEach(function(p){{if(p.getBoundingClientRect().top<=y)best=p}});if(best)mark(best.id.slice(1))}},{{passive:true}})}}
else{{var m=/^#t(\\d\\d)(?:-(\\d+))?$/.exec(location.hash);show(m&&document.getElementById('p'+m[1])?m[1]:'01');if(m&&m[2]){{var sb=document.querySelector('#p'+cur+' .sub button[data-k="'+m[2]+'"]');if(sb)sb.click()}}}}
var L={L},cd=document.getElementById('cd');
function p2(n){{return String(n).padStart(2,'0')}}
function tick(){{if(!L||!cd){{return}}var n=new Date(),d=Math.round((Date.UTC(L.y,L.m,L.d)-Date.UTC(n.getFullYear(),n.getMonth(),n.getDate()))/86400000);cd.style.display='block';var lb='<div class="lb">⏳ LIFTING '+p2(L.d)+'/'+p2(L.m+1)+'/'+L.y+'</div>';if(d<0){{cd.classList.add('late');cd.innerHTML=lb+'<div class="big">ĐÃ QUÁ HẠN '+p2(-d)+' Ngày</div>';return}}cd.classList.remove('late');cd.innerHTML=lb+(d===0?'<div class="big">HÔM NAY LIFTING</div>':'<div class="big">CÒN LẠI: '+p2(d)+' Ngày</div>')}}
tick();setInterval(tick,60000);
}})();</script></body></html>"""
    return html


def main():
    src = sys.argv[1] if len(sys.argv) > 1 else "."
    out = sys.argv[2] if len(sys.argv) > 2 else "."
    adir = os.path.join(out, "assets")
    os.makedirs(adir, exist_ok=True)
    files = sorted(set(glob.glob(os.path.join(src, "*.xlsx")) + glob.glob(os.path.join(src, "data", "*.xlsx"))),
                   key=lambda p: os.path.basename(p).lower())
    files = [f for f in files if not os.path.basename(f).startswith("~$")]
    if not files:
        print("Khong tim thay file .xlsx"); sys.exit(1)
    meta = json.load(open(os.path.join(HERE, "tabs.json"), encoding="utf-8"))
    icons = list(meta["icons"].values())
    tabs, sections = [], []
    report_date, lifting = "", None
    for n, f in enumerate(files):
        base = os.path.basename(f)
        print("Doc", base, flush=True)
        key = re.match(r"^(\d{2})", base)
        label = TAB_NAMES.get(key.group(1)) if key else None
        label = label or re.sub(r"[_]+", " ", os.path.splitext(base)[0])
        z = zipfile.ZipFile(f)
        theme = Theme(z)
        dxfs = load_dxfs(z, theme)
        wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
        subs, sheets_html = [], []
        allsh = sheet_list(z)
        if key and key.group(1) in SELECT:
            chosen = pick_sheets(allsh, SELECT[key.group(1)])
        else:
            chosen = [x for x in allsh if x["state"] == "visible" and x["name"] not in SKIP_SHEETS]
        for sh in chosen:
            area = sh["area"]
            if area is None:
                if not SHOW_DATA_SHEETS and not (key and key.group(1) in SELECT):
                    continue
                ws = wb[sh["name"]]
                area = (1, 1, min(ws.max_column or 1, 30), min(ws.max_row or 1, 300))
            if (area[2] - area[0] + 1) * (area[3] - area[1] + 1) > MAX_CELLS:
                print("   bo qua (qua lon):", sh["name"]); continue
            try:
                res = render_sheet(z, wb, sh["name"], sh["part"], area, theme, dxfs, adir)
            except Exception as e:
                import traceback; traceback.print_exc()
                print("   ! loi sheet", sh["name"], e); continue
            k = len(subs)
            subs.append(sh["name"])
            sheets_html.append(
                f'<div class="sheet" data-k="{k}" data-w="{res["w"]:.1f}" data-h="{res["h"]:.1f}"{{HID}}>'
                f'<div class="card"><div class="holder" style="width:{res["w"]:.1f}px;height:{res["h"]:.1f}px">'
                f'<div class="xl-sheet" style="position:relative;width:{res["w"]:.1f}px;height:{res["h"]:.1f}px;overflow:hidden;background:#fff">'
                f'{res["html"]}</div></div></div></div>')
            v = res["vals"]
            if not report_date:
                hit = find_text(v, r"^NGÀY BÁO CÁO")
                if hit:
                    r0, c0, _ = hit
                    for c in range(c0 + 1, c0 + 6):
                        x = v.get((r0, c))
                        if isinstance(x, (dt.datetime, dt.date)):
                            report_date = x.strftime("%d/%m/%Y"); break
                        if isinstance(x, str) and re.match(r"\d{1,2}/\d{1,2}/\d{4}", x.strip()):
                            report_date = x.strip(); break
            if not lifting:
                for val in v.values():
                    if isinstance(val, str):
                        m = re.search(r"Lifting\s*Zone\s*1\s*:\s*(\d{1,2})/(\d{1,2})/(\d{4})", val, re.I)
                        if m: lifting = tuple(int(x) for x in (m.group(3), m.group(2), m.group(1))); break
        if not subs:
            print("   (khong co sheet hien/vung in)"); continue
        idx = len(tabs)
        nn = "%02d" % (idx + 1)
        tabs.append((nn, label, icons[idx % len(icons)]))
        sections.append((nn, label, subs, sheets_html))
        wb.close()
    css = open(os.path.join(HERE, "shell.css"), encoding="utf-8").read()
    logo = next((x for x in os.listdir(adir) if x.startswith("logo.")), None)
    if not logo:
        for x in os.listdir(HERE):
            pass
    now = dt.datetime.utcnow() + dt.timedelta(hours=7)
    L = ('{"y":%d,"m":%d,"d":%d}' % (lifting[0], lifting[1] - 1, lifting[2])) if lifting else "null"
    for fn, mode in (("index.html", "all"), ("chi-tiet.html", "tab")):
        html = make_page(mode, tabs, sections, css, logo, report_date, now, L)
        with open(os.path.join(out, fn), "w", encoding="utf-8") as fh:
            fh.write(html)
        print("Xong:", fn, f"({len(html)//1024} KB)")




if __name__ == "__main__":
    main()
