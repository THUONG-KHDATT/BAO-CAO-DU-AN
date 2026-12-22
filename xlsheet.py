"""xlsheet.py - dung 1 sheet Excel (vung in) thanh khoi HTML dinh vi tuyet doi."""
import re, os, hashlib
import xml.etree.ElementTree as ET
from html import escape as esc
from openpyxl.utils import get_column_letter as CL
from xlrender import *

BORDER = {"thin": (1, "solid"), "medium": (2, "solid"), "thick": (3, "solid"), "hair": (1, "dotted"),
          "dotted": (1, "dotted"), "dashed": (1, "dashed"), "dashDot": (1, "dashed"), "dashDotDot": (1, "dashed"),
          "mediumDashed": (2, "dashed"), "mediumDashDot": (2, "dashed"), "mediumDashDotDot": (2, "dashed"),
          "slantDashDot": (2, "dashed"), "double": (3, "double")}


def font_family(name):
    n = (name or "").lower()
    if any(k in n for k in ("times", "cambria", "georgia", "garamond", "palatino", "book antiqua")):
        return "'Times New Roman',Times,'Liberation Serif',serif"
    if any(k in n for k in ("courier", "consolas")):
        return "'Courier New',Courier,monospace"
    if "arial" in n or "tahoma" in n or "verdana" in n or "segoe" in n:
        return f"'{name}',Arial,'Liberation Sans',Helvetica,sans-serif"
    return "Calibri,Carlito,'Segoe UI',Arial,'Liberation Sans',sans-serif"


def resolve_style(c, theme):
    f, fl, al, b = c.font, c.fill, c.alignment, c.border
    fg = color_of(f.color, theme, "#000000") if f is not None else "#000000"
    bg = None
    if fl is not None and fl.patternType == "solid":
        bg = color_of(fl.fgColor, theme, None)
        if bg and bg.upper() == "#000000" and fl.fgColor.type == "rgb" and fl.fgColor.rgb in ("00000000",):
            bg = None
    sides = {}
    for k in ("left", "right", "top", "bottom"):
        s = getattr(b, k, None)
        if s is not None and s.style in BORDER:
            w, st = BORDER[s.style]
            sides[k] = (w, st, color_of(s.color, theme, "#000000") if s.color is not None else "#000000")
    return dict(font=f.name, sz=float(f.sz or 11), b=bool(f.b), i=bool(f.i), u=bool(f.u and f.u != "none"),
                st=bool(f.strike), fg=fg, bg=bg, h=al.horizontal, v=al.vertical, wrap=bool(al.wrap_text),
                ind=int(al.indent or 0), rot=al.textRotation or 0, nf=c.number_format, sides=sides)


def save_asset(data, ext, adir):
    h = hashlib.sha1(data).hexdigest()[:12]
    fn = f"{h}.{ext}"
    p = os.path.join(adir, fn)
    if not os.path.exists(p):
        with open(p, "wb") as fh:
            fh.write(data)
    return "assets/" + fn


class CF:
    """Dinh dang co dieu kien."""

    def __init__(self, root, dxfs, theme, vals):
        self.rules = []
        self.vals = vals
        self.dxfs = dxfs
        self.theme = theme
        for cf in root.findall(q(M, "conditionalFormatting")):
            ranges = [parse_area(x) for x in cf.get("sqref", "").split()]
            ranges = [r for r in ranges if r]
            if not ranges: continue
            for rule in cf.findall(q(M, "cfRule")):
                self.rules.append((int(rule.get("priority", "9999")), ranges, rule))
        self.rules.sort(key=lambda x: x[0])
        self.bars, self.fillc, self.over = {}, {}, {}

    def get(self, r, c):
        return self.vals.get((r, c))

    def cells(self, ranges):
        for c1, r1, c2, r2 in ranges:
            for r in range(r1, r2 + 1):
                for c in range(c1, c2 + 1):
                    yield r, c

    def numbers(self, ranges):
        return [v for r, c in self.cells(ranges) for v in [self.vals.get((r, c))] if isinstance(v, (int, float)) and not isinstance(v, bool)]

    def apply(self, area):
        a1, b1, a2, b2 = area
        for prio, ranges, rule in self.rules:
            # chi giu o nam trong vung in
            rs = [(max(c1, a1), max(r1, b1), min(c2, a2), min(r2, b2)) for c1, r1, c2, r2 in ranges]
            rs = [x for x in rs if x[0] <= x[2] and x[1] <= x[3]]
            if not rs: continue
            t = rule.get("type")
            try:
                if t == "dataBar": self.databar(ranges, rs, rule)
                elif t == "colorScale": self.cscale(ranges, rs, rule)
                elif t in ("cellIs", "expression", "containsText", "notContainsText", "beginsWith", "endsWith", "duplicateValues", "uniqueValues", "containsBlanks", "notContainsBlanks"):
                    self.cond(ranges, rs, rule, t)
            except Err:
                pass

    def dxf(self, rule):
        i = rule.get("dxfId")
        return self.dxfs[int(i)] if i is not None and int(i) < len(self.dxfs) else None

    def cond(self, ranges, rs, rule, t):
        dx = self.dxf(rule)
        if not dx: return
        forms = [f.text for f in rule.findall(q(M, "formula"))]
        c0, r0 = ranges[0][0], ranges[0][1]
        dup = None
        if t in ("duplicateValues", "uniqueValues"):
            from collections import Counter
            cnt = Counter(self.vals.get(x) for x in self.cells(ranges) if self.vals.get(x) not in (None, ""))
        ex = [Expr(f, self.get, (r0, c0)) for f in forms] if forms else []
        op = rule.get("operator")
        for r, c in self.cells(rs):
            v = self.vals.get((r, c))
            dr, dc = r - r0, c - c0
            ok = False
            try:
                if t == "cellIs":
                    a = ex[0].run(dr, dc)
                    if op in ("between", "notBetween"):
                        b = ex[1].run(dr, dc)
                        inside = compare(v, ">=", a) and compare(v, "<=", b)
                        ok = inside if op == "between" else not inside
                    else:
                        m = {"lessThan": "<", "lessThanOrEqual": "<=", "greaterThan": ">", "greaterThanOrEqual": ">=", "equal": "=", "notEqual": "<>"}[op]
                        ok = compare(v, m, a)
                elif t in ("duplicateValues", "uniqueValues"):
                    k = cnt.get(v, 0) if v not in (None, "") else 0
                    ok = k > 1 if t == "duplicateValues" else k == 1
                elif t == "containsBlanks": ok = v in (None, "")
                elif t == "notContainsBlanks": ok = v not in (None, "")
                else:
                    x = ex[0].run(dr, dc)
                    ok = bool(x) and not is_err(x) if not isinstance(x, (int, float)) else x != 0
            except Err:
                ok = False
            if ok:
                d = self.over.setdefault((r, c), {})
                for k in ("bg", "fg", "b", "i"):
                    if dx.get(k) is not None and k not in d:
                        d[k] = dx[k]

    def cfvo(self, e, nums, default):
        t = e.get("type"); v = e.get("val")
        if not nums: return None
        lo, hi = min(nums), max(nums)
        if t == "min": return lo
        if t == "max": return hi
        if t == "num":
            try: return float(v)
            except Exception: return float(Expr(v, self.get, (1, 1)).run(0, 0)) if v else default
        if t == "percent": return lo + (hi - lo) * float(v) / 100
        if t == "percentile":
            s = sorted(nums); k = (len(s) - 1) * float(v) / 100
            f = int(k); c = min(f + 1, len(s) - 1)
            return s[f] + (s[c] - s[f]) * (k - f)
        if t == "formula":
            return _num(Expr(v, self.get, (1, 1)).run(0, 0))
        return default

    def databar(self, ranges, rs, rule):
        db = rule.find(q(M, "dataBar"))
        nums = self.numbers(ranges)
        if not nums: return
        vos = db.findall(q(M, "cfvo"))
        lo = self.cfvo(vos[0], nums, min(nums)); hi = self.cfvo(vos[1], nums, max(nums))
        col = db.find(q(M, "color"))
        color = "#638EC6"
        if col is not None:
            if col.get("rgb"): color = "#" + col.get("rgb")[-6:]
            elif col.get("theme") is not None: color = "#" + tint_hex(self.theme.idx(int(col.get("theme"))), float(col.get("tint", 0)))
        show = db.get("showValue") != "0"
        for r, c in self.cells(rs):
            v = self.vals.get((r, c))
            if isinstance(v, (int, float)) and not isinstance(v, bool) and hi is not None and hi != lo:
                p = max(0.0, min(1.0, (v - lo) / (hi - lo)))
                self.bars[(r, c)] = (p, color, show)

    def cscale(self, ranges, rs, rule):
        cs = rule.find(q(M, "colorScale"))
        nums = self.numbers(ranges)
        if not nums: return
        vos = cs.findall(q(M, "cfvo")); cols = cs.findall(q(M, "color"))
        def hexc(e):
            if e.get("rgb"): return e.get("rgb")[-6:]
            if e.get("theme") is not None: return tint_hex(self.theme.idx(int(e.get("theme"))), float(e.get("tint", 0)))
            return "FFFFFF"
        stops = [(self.cfvo(v, nums, 0), hexc(c)) for v, c in zip(vos, cols)]
        for r, c in self.cells(rs):
            v = self.vals.get((r, c))
            if not isinstance(v, (int, float)) or isinstance(v, bool): continue
            if v <= stops[0][0]: col = stops[0][1]
            elif v >= stops[-1][0]: col = stops[-1][1]
            else:
                for (a, ca), (b, cb) in zip(stops, stops[1:]):
                    if a <= v <= b:
                        t = (v - a) / (b - a) if b != a else 0
                        ra, rb = [int(ca[i:i + 2], 16) for i in (0, 2, 4)], [int(cb[i:i + 2], 16) for i in (0, 2, 4)]
                        col = "%02X%02X%02X" % tuple(round(x + (y - x) * t) for x, y in zip(ra, rb))
                        break
            self.fillc[(r, c)] = "#" + col


def render_sheet(z, wb, name, part, area, theme, dxfs, adir):
    root = ET.fromstring(z.read(part))
    c1, r1, c2, r2 = area
    geo = SheetGeo(root, area, default_mdw(z))
    X, Y = {c1: 0.0}, {r1: 0.0}
    for c in range(c1, c2 + 1): X[c + 1] = X[c] + geo.colpx(c)
    for r in range(r1, r2 + 1): Y[r + 1] = Y[r] + geo.rowpx(r)
    W, H = X[c2 + 1], Y[r2 + 1]

    def colx(c):
        if c in X: return X[c]
        if c < c1: return -sum(geo.colpx(k) for k in range(c, c1))
        return X[c2 + 1] + sum(geo.colpx(k) for k in range(c2 + 1, c))

    def rowy(r):
        if r in Y: return Y[r]
        if r < r1: return -sum(geo.rowpx(k) for k in range(r, r1))
        return Y[r2 + 1] + sum(geo.rowpx(k) for k in range(r2 + 1, r))

    # ---- doc o
    ws = wb[name]
    grid, vals, styles, cache = {}, {}, {}, {}
    for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2):
        for cell in row:
            if type(cell).__name__ == "EmptyCell": continue
            r, c = cell.row, cell.column
            if r is None or c is None: continue
            v = cell.value
            if v is not None: vals[(r, c)] = v
            sk = cell._style_id
            st = cache.get(sk)
            if st is None:
                st = cache[sk] = resolve_style(cell, theme)
            if v is not None or st["bg"] or st["sides"]:
                grid[(r, c)] = (v, st)
    mtop, mchild = {}, {}
    for m in geo.merges:
        mc1, mr1, mc2, mr2 = m
        if mc2 < c1 or mc1 > c2 or mr2 < r1 or mr1 > r2: continue
        mtop[(mr1, mc1)] = m
        for r in range(mr1, mr2 + 1):
            for c in range(mc1, mc2 + 1):
                if (r, c) != (mr1, mc1): mchild[(r, c)] = m
    cf = CF(root, dxfs, theme, vals)
    cf.apply(area)

    def box(r, c):
        m = mtop.get((r, c))
        if m:
            mc1, mr1, mc2, mr2 = m
            return colx(mc1), rowy(mr1), colx(mc2 + 1) - colx(mc1), rowy(mr2 + 1) - rowy(mr1), mc2, mr2
        return colx(c), rowy(r), colx(c + 1) - colx(c), rowy(r + 1) - rowy(r), c, r

    fills, texts, edges = [], [], {}
    # ---- vien
    def setedge(key, val):
        o = edges.get(key)
        if o is None or val[0] >= o[0]:
            edges[key] = val
    for (r, c), (v, st) in grid.items():
        for side, (w, ss, col) in st["sides"].items():
            if side == "left": k, a, b = ("v", c, r), (r, c - 1), (r, c)
            elif side == "right": k, a, b = ("v", c + 1, r), (r, c), (r, c + 1)
            elif side == "top": k, a, b = ("h", r, c), (r - 1, c), (r, c)
            else: k, a, b = ("h", r + 1, c), (r, c), (r + 1, c)
            ma = mchild.get(a) or mtop.get(a); mb = mchild.get(b) or mtop.get(b)
            if ma is not None and ma == mb: continue
            if not (c1 <= (k[1] if k[0] == "v" else k[2]) <= c2 + 1 and r1 <= (k[2] if k[0] == "v" else k[1]) <= r2 + 1): continue
            setedge(k, (w, ss, col))
    lines = []
    byk = {}
    for k, val in edges.items():
        if k[0] == "v": byk.setdefault(("v", k[1], val), []).append(k[2])
        else: byk.setdefault(("h", k[1], val), []).append(k[2])
    for (typ, fixed, val), idxs in byk.items():
        idxs.sort()
        runs, s, p = [], idxs[0], idxs[0]
        for i in idxs[1:]:
            if i == p + 1: p = i
            else: runs.append((s, p)); s = p = i
        runs.append((s, p))
        w, ss, col = val
        for a, b in runs:
            if typ == "v":
                x = colx(fixed); y0 = rowy(a); y1 = rowy(b + 1)
                if y1 - y0 <= 0: continue
                if ss == "solid": sty = f"left:{x-w/2:.2f}px;top:{y0:.2f}px;width:{w}px;height:{y1-y0:.2f}px;background:{col}"
                else: sty = f"left:{x-w/2:.2f}px;top:{y0:.2f}px;width:0;height:{y1-y0:.2f}px;border-left:{w}px {ss} {col}"
            else:
                y = rowy(fixed); x0 = colx(a); x1 = colx(b + 1)
                if x1 - x0 <= 0: continue
                if ss == "solid": sty = f"left:{x0:.2f}px;top:{y-w/2:.2f}px;width:{x1-x0:.2f}px;height:{w}px;background:{col}"
                else: sty = f"left:{x0:.2f}px;top:{y-w/2:.2f}px;width:{x1-x0:.2f}px;height:0;border-top:{w}px {ss} {col}"
            lines.append(f'<i class="xb" style="{sty}"></i>')

    # ---- nen va chu
    def empty(r, c):
        return (r, c) not in vals or vals[(r, c)] in (None, "")

    for (r, c) in sorted(grid.keys()):
        if (r, c) in mchild: continue
        v, st = grid[(r, c)]
        ov = cf.over.get((r, c), {})
        bg = ov.get("bg") or cf.fillc.get((r, c)) or st["bg"]
        x, y, w, h, ec, er = box(r, c)
        if w <= 0 or h <= 0: continue
        bar = cf.bars.get((r, c))
        if bg or bar:
            inner = ""
            if bar:
                inner = f'<div class="xl-bar" style="width:{bar[0]*100:.1f}%;background:{bar[1]}"></div>'
            fills.append(f'<div class="xl-c" style="left:{x:.2f}px;top:{y:.2f}px;width:{w:.2f}px;height:{h:.2f}px;{("background:"+bg+";") if bg else ""}">{inner}</div>')
        if v is None or v == "": continue
        if bar and not bar[2]: continue
        txt = fmt_value(v, st["nf"])
        if txt == "": continue
        fg = ov.get("fg") or st["fg"]
        bold = st["b"] if ov.get("b") is None else ov["b"]
        ital = st["i"] if ov.get("i") is None else ov["i"]
        h_al = st["h"]
        if h_al in (None, "general"):
            h_al = "right" if isinstance(v, (int, float)) and not isinstance(v, bool) else ("center" if isinstance(v, bool) else "left")
        if h_al in ("centerContinuous", "distributed"): h_al = "center"
        if h_al == "fill": h_al = "left"
        jc = {"left": "flex-start", "center": "center", "right": "flex-end", "justify": "flex-start"}.get(h_al, "flex-start")
        ai = {"top": "flex-start", "center": "center", "bottom": "flex-end", "justify": "flex-start", "distributed": "center"}.get(st["v"] or "bottom", "flex-end")
        wrap = st["wrap"] or "\n" in txt
        lx, lw = x, w
        if not wrap and (r, c) not in mtop and isinstance(v, str) and st["rot"] in (0, None):
            def spill(dc):
                tot, k = 0.0, 1
                while c1 <= c + dc * k <= c2 and empty(r, c + dc * k) and (r, c + dc * k) not in mchild and (r, c + dc * k) not in mtop and not cf.bars.get((r, c + dc * k)):
                    tot += geo.colpx(c + dc * k); k += 1
                return tot
            if h_al == "left": lw = w + spill(1)
            elif h_al == "right": e = spill(-1); lx = x - e; lw = w + e
            elif h_al == "center":
                e = min(spill(1), spill(-1)); lx = x - e; lw = w + 2 * e
        css = [f"color:{fg}", f"font-size:{st['sz']}pt", f"font-family:{font_family(st['font'])}"]
        if bold: css.append("font-weight:bold")
        if ital: css.append("font-style:italic")
        deco = (["underline"] if st["u"] else []) + (["line-through"] if st["st"] else [])
        if deco: css.append("text-decoration:" + " ".join(deco))
        if wrap: css.append(f"text-align:{h_al};width:100%")
        rot = st["rot"]
        if rot in (90,): css.append("writing-mode:vertical-rl;transform:rotate(180deg)")
        elif rot in (180, 255): css.append("writing-mode:vertical-rl")
        pad = f"padding:0 2px 0 {2 + st['ind']*9}px;" if st["ind"] else "padding:0 2px;"
        texts.append(f'<div class="xl-c" style="left:{lx:.2f}px;top:{y:.2f}px;width:{lw:.2f}px;height:{h:.2f}px;justify-content:{jc};align-items:{ai};{pad}">'
                     f'<span class="xl-t{" wrap" if wrap else ""}" style="{";".join(css)}">{esc(txt)}</span></div>')

    # ---- hinh ve (anh, shape, bieu do)
    draw = []
    rels = rels_of(z, part)
    dpart = next((t for k, (typ, t) in rels.items() if typ == "drawing"), None)
    chartr = ChartRenderer(theme)
    if dpart and dpart in z.namelist():
        droot = ET.fromstring(z.read(dpart))
        drels = rels_of(z, dpart)
        EMU = 9525.0

        def anchor_box(an):
            tag = an.tag.split("}")[1]
            fr = an.find(q(XDR, "from"))
            def pos(e):
                return (int(e.find(q(XDR, "col")).text), int(e.find(q(XDR, "colOff")).text),
                        int(e.find(q(XDR, "row")).text), int(e.find(q(XDR, "rowOff")).text))
            if tag == "absoluteAnchor":
                p = an.find(q(XDR, "pos")); e = an.find(q(XDR, "ext"))
                return int(p.get("x")) / EMU, int(p.get("y")) / EMU, int(e.get("cx")) / EMU, int(e.get("cy")) / EMU
            fc, fco, frr, fro = pos(fr)
            x = colx(fc + 1) + fco / EMU; y = rowy(frr + 1) + fro / EMU
            if tag == "twoCellAnchor":
                tc, tco, trr, tro = pos(an.find(q(XDR, "to")))
                return x, y, colx(tc + 1) + tco / EMU - x, rowy(trr + 1) + tro / EMU - y
            e = an.find(q(XDR, "ext"))
            return x, y, int(e.get("cx")) / EMU, int(e.get("cy")) / EMU

        for an in droot:
            if not an.tag.endswith("Anchor"): continue
            try:
                x, y, w, h = anchor_box(an)
            except Exception:
                continue
            if w <= 1 or h <= 1: continue
            if x > W or y > H or x + w < 0 or y + h < 0: continue
            pos = f"left:{x:.1f}px;top:{y:.1f}px;width:{w:.1f}px;height:{h:.1f}px"
            pic = an.find(q(XDR, "pic"))
            gf = an.find(q(XDR, "graphicFrame"))
            sp = an.find(q(XDR, "sp"))
            if pic is not None:
                bl = pic.find(".//" + q(A, "blip"))
                rid = bl.get(q(R, "embed")) if bl is not None else None
                if rid and rid in drels:
                    mp = drels[rid][1]
                    ext = mp.rsplit(".", 1)[-1].lower()
                    if ext in ("png", "jpg", "jpeg", "gif", "webp", "bmp") and mp in z.namelist():
                        url = save_asset(z.read(mp), "jpg" if ext == "jpeg" else ext, adir)
                        sr = pic.find(".//" + q(A, "srcRect"))
                        if sr is not None and any(sr.get(k) for k in ("l", "t", "r", "b")):
                            l, t, rr, b = [int(sr.get(k, 0)) / 100000 for k in ("l", "t", "r", "b")]
                            fw = w / max(1e-6, 1 - l - rr); fh = h / max(1e-6, 1 - t - b)
                            draw.append(f'<div class="xl-pic" style="{pos};overflow:hidden"><img src="{url}" alt="" style="position:absolute;left:{-l*fw:.1f}px;top:{-t*fh:.1f}px;width:{fw:.1f}px;height:{fh:.1f}px"></div>')
                        else:
                            draw.append(f'<img class="xl-pic" src="{url}" alt="" style="{pos}">')
            elif gf is not None:
                cr = gf.find(".//" + q(C, "chart"))
                rid = cr.get(q(R, "id")) if cr is not None else None
                if rid and rid in drels and drels[rid][1] in z.namelist():
                    try:
                        svg = chartr.render(z.read(drels[rid][1]), w, h)
                    except Exception as e:
                        svg = None
                        print("  ! loi bieu do:", e)
                    if svg:
                        draw.append(f'<div class="xl-chart" style="{pos}">{svg}</div>')
            elif sp is not None:
                draw.append(render_shape(sp, pos, theme))
            elif an.find(q(XDR, "grpSp")) is not None:
                draw.append(render_group(an.find(q(XDR, "grpSp")), pos, theme))
    body = "".join(fills) + "".join(lines) + "".join(texts) + "".join(draw)
    return dict(html=body, w=W, h=H, vals=vals)


PUA = {0xf096: '◆', 0xf097: '◆', 0xf076: '❖'}


def _xf(el):
    """a:xfrm cua mot hinh/nhom -> (off, ext, chOff, chExt, rot, flipH, flipV) don vi EMU."""
    xf = el.find(".//" + q(A, "xfrm"))
    if xf is None: return None
    def g(n, a, b):
        e = xf.find(q(A, n))
        return (float(e.get(a)), float(e.get(b))) if e is not None else None
    return (g("off", "x", "y"), g("ext", "cx", "cy"), g("chOff", "x", "y"), g("chExt", "cx", "cy"),
            int(xf.get("rot", "0")) / 60000.0, xf.get("flipH") == "1", xf.get("flipV") == "1")


def render_group(grp, pos, theme):
    """Nhom hinh (grpSp): ve de quy, cac hinh con dat theo ti le % trong khung cua nhom."""
    gp = grp.find(q(XDR, "grpSpPr"))
    xf = _xf(gp) if gp is not None else None
    tr = ""
    if xf:
        _, _, _, _, rot, fh, fv = xf
        if rot or fh or fv:
            tr = f"transform:rotate({rot:.1f}deg) scale({-1 if fh else 1},{-1 if fv else 1});transform-origin:50% 50%;"
    out = []
    if xf and xf[2] and xf[3] and xf[3][0] > 0 and xf[3][1] > 0:
        co, ce = xf[2], xf[3]
        for c in grp:
            tag = c.tag.split("}")[1]
            if tag not in ("sp", "grpSp"): continue
            cx = _xf(c.find(q(XDR, "grpSpPr")) if tag == "grpSp" else c.find(q(XDR, "spPr")))
            if not cx or not cx[0] or not cx[1]: continue
            (ox, oy), (ew, eh) = cx[0], cx[1]
            cp = (f"left:{(ox-co[0])/ce[0]*100:.3f}%;top:{(oy-co[1])/ce[1]*100:.3f}%;"
                  f"width:{ew/ce[0]*100:.3f}%;height:{eh/ce[1]*100:.3f}%")
            if tag == "grpSp":
                out.append(render_group(c, cp, theme))
            else:
                out.append(render_shape(c, cp, theme))
    return f'<div class="xl-grp" style="position:absolute;{pos};{tr}">{"".join(out)}</div>'


def render_shape(sp, pos, theme):
    spr = sp.find(q(XDR, "spPr"))
    fill = None
    if spr is not None:
        sf = spr.find(q(A, "solidFill"))
        if sf is not None: fill = drawing_color(sf, theme)
        ln = spr.find(q(A, "ln"))
        line = None
        if ln is not None and ln.find(q(A, "noFill")) is None:
            lc = drawing_color(ln.find(q(A, "solidFill")), theme)
            if lc: line = (max(1, int(ln.get("w", "9525")) / 9525), lc)
        geom = spr.find(q(A, "prstGeom"))
        prst = geom.get("prst") if geom is not None else "rect"
    else:
        line, prst = None, "rect"
    if spr is not None and prst in ("frame", "halfFrame") and fill:
        gd = {g.get("name"): int(g.get("fmla").split()[-1]) for g in spr.iter(q(A, "gd"))}
        xe = _xf(sp.find(q(XDR, "spPr")))
        cw, ch = (xe[1] if xe and xe[1] else (100.0, 100.0))
        ss = min(cw, ch)
        if prst == "frame":
            t = ss * gd.get("adj1", 12500) / 100000
            poly = (f'<path fill-rule="evenodd" d="M0 0H{cw:.0f}V{ch:.0f}H0Z M{t:.0f} {t:.0f}V{ch-t:.0f}H{cw-t:.0f}V{t:.0f}Z" fill="{fill}"/>')
        else:
            y1 = ss * gd.get("adj1", 33333) / 100000
            x1 = ss * gd.get("adj2", 33333) / 100000
            x2 = max(x1, cw - y1); y2 = max(y1, ch - x1)
            poly = f'<polygon points="0,0 {cw:.0f},0 {x2:.0f},{y1:.0f} {x1:.0f},{y1:.0f} {x1:.0f},{y2:.0f} 0,{ch:.0f}" fill="{fill}"/>'
        return (f'<div class="xl-shape" style="position:absolute;{pos}"><svg width="100%" height="100%" viewBox="0 0 {cw:.0f} {ch:.0f}" '
                f'preserveAspectRatio="none" style="display:block;overflow:visible">{poly}</svg></div>')
    rad = "border-radius:50%;" if prst == "ellipse" else ("border-radius:8px;" if prst in ("roundRect",) else "")
    tx = sp.find(q(XDR, "txBody"))
    inner = ""
    anchor = "flex-start"
    if tx is not None:
        bp = tx.find(q(A, "bodyPr"))
        if bp is not None:
            anchor = {"ctr": "center", "b": "flex-end", "t": "flex-start"}.get(bp.get("anchor", "t"), "flex-start")
        paras = []
        for p in tx.findall(q(A, "p")):
            pp = p.find(q(A, "pPr"))
            al = {"ctr": "center", "r": "right", "l": "left", "just": "justify"}.get(pp.get("algn", "l") if pp is not None else "l", "left")
            runs = []
            for r in p:
                if r.tag.endswith("}r") or r.tag.endswith("}fld"):
                    t = r.find(q(A, "t"))
                    if t is None or t.text is None: continue
                    rp = r.find(q(A, "rPr"))
                    css = []
                    if rp is not None:
                        if rp.get("sz"): css.append(f"font-size:{int(rp.get('sz'))/100}pt")
                        if rp.get("b") == "1": css.append("font-weight:bold")
                        if rp.get("i") == "1": css.append("font-style:italic")
                        c = drawing_color(rp.find(q(A, "solidFill")), theme)
                        if c: css.append(f"color:{c}")
                        lt = rp.find(q(A, "latin"))
                        if lt is not None and lt.get("typeface"): css.append(f"font-family:{font_family(lt.get('typeface'))}")
                    runs.append(f'<span style="{";".join(css)}">{esc(t.text.translate(PUA)).replace('◆','<span style="font-size:.55em;vertical-align:middle">◆</span>').replace('❖','<span style="font-size:.7em;vertical-align:middle">❖</span>')}</span>')
            paras.append(f'<div style="text-align:{al};white-space:pre-wrap">{"".join(runs) or "&nbsp;"}</div>')
        inner = "".join(paras)
    st = f"{pos};display:flex;flex-direction:column;justify-content:{anchor};overflow:hidden;{rad}"
    if fill: st += f"background:{fill};"
    if line: st += f"border:{line[0]:.0f}px solid {line[1]};"
    if not inner and not fill and not line: return ""
    return f'<div class="xl-shape" style="{st};font-size:11pt;line-height:1.2">{inner}</div>'
