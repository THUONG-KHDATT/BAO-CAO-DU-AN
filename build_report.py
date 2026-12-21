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
SHOW_DATA_SHEETS = False     # True = lay ca sheet hien nhung khong co vung in (du lieu tho)
MAX_CELLS = 40000            # bo qua sheet qua lon
SKIP_SHEETS = []             # ten sheet muon bo them, vd ["Capnhat tuan"]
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


def find_text(vals, pat):
    for (r, c), v in sorted(vals.items()):
        if isinstance(v, str) and re.search(pat, v):
            return r, c, v
    return None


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
    tabs, panels = [], []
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
        for sh in sheet_list(z):
            if sh["state"] != "visible" or sh["name"] in SKIP_SHEETS:
                continue
            area = sh["area"]
            if area is None:
                if not SHOW_DATA_SHEETS:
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
                f'<div class="sheet" data-k="{k}" data-w="{res["w"]:.1f}" data-h="{res["h"]:.1f}"{"" if k == 0 else " hidden"}>'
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
        subbtn = "".join(f'<button data-k="{i}" class="{"on" if i == 0 else ""}">{esc(s)}</button>' for i, s in enumerate(subs))
        panels.append(f'<section class="panel" id="p{nn}"><div class="tools"><div class="sub">{subbtn}</div><div class="zoom"><span>🔍</span><button data-z="fit" class="on">Vừa khít</button><button data-z="1">100%</button><button data-z="1.6">160%</button></div></div>'
                      f'<div class="stage">{"".join(sheets_html)}</div></section>')
        wb.close()
    css = open(os.path.join(HERE, "shell.css"), encoding="utf-8").read()
    logo = next((x for x in os.listdir(adir) if x.startswith("logo.")), None)
    if not logo:
        for x in os.listdir(HERE):
            pass
    now = dt.datetime.utcnow() + dt.timedelta(hours=7)
    L = ('{"y":%d,"m":%d,"d":%d}' % (lifting[0], lifting[1] - 1, lifting[2])) if lifting else "null"
    tabhtml = "".join(f'<button class="tab{" on" if i == 0 else ""}" data-n="{nn}" data-l="{esc(lb)}"><span class="ic">{ic}</span>{esc(lb)}</button>'
                      for i, (nn, lb, ic) in enumerate(tabs))
    html = f"""<!DOCTYPE html><html lang="vi"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover"><title>Báo cáo điều hành – {esc(PROJECT.replace('DỰ ÁN: ',''))}</title><style>
{css}
</style><style>.stage{{overflow-x:auto}}.holder{{will-change:transform}}</style></head><body>
<div class="hdr">
  <img alt="Đại Dũng" src="assets/{logo or 'logo.png'}">
  <div class="co">
    <h1>{COMPANY}</h1>
    <p>{ADDRESS}</p>
  </div>
  <div class="rt"><b>{DEPT}</b><span class="pill dd" id="dataDate">Ngày báo cáo: {esc(report_date or now.strftime('%d/%m/%Y'))}</span></div>
</div>
<div class="sticky"><div class="bar"><div class="ttl"><div class="rpt" id="rpt">BÁO CÁO TỔNG QUAN</div><h2>{esc(PROJECT)}</h2></div><div class="cd" id="cd" style="display:none"></div></div>
<div class="tabs"><div class="list">{tabhtml}</div><div class="menuWrap"><button class="menuBtn" id="pdf">🖶 Xuất PDF</button></div></div></div>
{"".join(panels)}
<script>(function(){{
var tabs=document.querySelectorAll('.tab'),cur='01',Z='fit';
function show(n){{cur=n;tabs.forEach(function(b){{b.classList.toggle('on',b.dataset.n===n);if(b.dataset.n===n){{var r=document.getElementById('rpt');if(r)r.textContent=n==='01'?'BÁO CÁO TỔNG QUAN':'BÁO CÁO '+b.dataset.l.toUpperCase()}}}});document.querySelectorAll('.panel').forEach(function(p){{p.hidden=p.id!=='p'+n}});fit()}}
function fit(){{var p=document.getElementById('p'+cur);if(!p)return;var sh=p.querySelector('.sheet:not([hidden])');if(!sh)return;var w=+sh.dataset.w,h=+sh.dataset.h;var av=document.documentElement.clientWidth-32;var s=Z==='fit'?Math.min(1.6,av/w):+Z;var c=sh.querySelector('.card'),hd=sh.querySelector('.holder');hd.style.transform='scale('+s+')';c.style.width=Math.round(w*s)+'px';c.style.height=Math.round(h*s)+'px'}}
tabs.forEach(function(b){{b.onclick=function(){{show(b.dataset.n);try{{history.replaceState(null,'','#t'+b.dataset.n)}}catch(e){{}}}}}});
document.querySelectorAll('.sub button').forEach(function(b){{b.onclick=function(){{var p=b.closest('.panel');p.querySelectorAll('.sub button').forEach(function(x){{x.classList.toggle('on',x===b)}});p.querySelectorAll('.sheet').forEach(function(s){{s.hidden=s.dataset.k!==b.dataset.k}});fit();try{{history.replaceState(null,'','#t'+cur+(b.dataset.k==='0'?'':'-'+b.dataset.k))}}catch(e){{}}}}}});
document.querySelectorAll('.zoom button').forEach(function(b){{b.onclick=function(){{Z=b.dataset.z;document.querySelectorAll('.zoom button').forEach(function(x){{x.classList.toggle('on',x.dataset.z===Z)}});fit()}}}});
var pdf=document.getElementById('pdf');if(pdf)pdf.onclick=function(){{window.print()}};
window.addEventListener('resize',fit);
var m=/^#t(\\d\\d)(?:-(\\d+))?$/.exec(location.hash);show(m&&document.getElementById('p'+m[1])?m[1]:'01');if(m&&m[2]){{var sb=document.querySelector('#p'+cur+' .sub button[data-k="'+m[2]+'"]');if(sb)sb.click()}}
var L={L},cd=document.getElementById('cd');
function p2(n){{return String(n).padStart(2,'0')}}
function tick(){{if(!L||!cd){{return}}var n=new Date(),d=Math.round((Date.UTC(L.y,L.m,L.d)-Date.UTC(n.getFullYear(),n.getMonth(),n.getDate()))/86400000);cd.style.display='block';var lb='<div class="lb">⏳ LIFTING '+p2(L.d)+'/'+p2(L.m+1)+'/'+L.y+'</div>';if(d<0){{cd.classList.add('late');cd.innerHTML=lb+'<div class="big">ĐÃ QUÁ HẠN '+p2(-d)+' Ngày</div>';return}}cd.classList.remove('late');cd.innerHTML=lb+(d===0?'<div class="big">HÔM NAY LIFTING</div>':'<div class="big">CÒN LẠI: '+p2(d)+' Ngày</div>')}}
tick();setInterval(tick,60000);
}})();</script></body></html>"""
    with open(os.path.join(out, "index.html"), "w", encoding="utf-8") as fh:
        fh.write(html)
    print("Xong:", len(tabs), "tab ->", os.path.join(out, "index.html"), f"({len(html)//1024} KB)")


if __name__ == "__main__":
    main()
