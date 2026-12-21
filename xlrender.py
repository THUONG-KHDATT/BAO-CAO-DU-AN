"""
xlrender.py - Dung lai sheet Excel thanh HTML dinh vi tuyet doi (giong Excel):
o, mau nen, vien, chu, o gop, hinh anh, hinh ve, bieu do cot/duong, dinh dang co dieu kien.
Chi dung thu vien chuan + openpyxl.
"""
import re, zipfile, hashlib, math, os, colorsys, datetime as dt
import xml.etree.ElementTree as ET
from html import escape as esc
import openpyxl
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.styles.colors import COLOR_INDEX

M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PR = "http://schemas.openxmlformats.org/package/2006/relationships"
XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"


def q(ns, t):
    return "{%s}%s" % (ns, t)


# ------------------------------------------------------------------ mau sac
class Theme:
    def __init__(self, z):
        self.c = ["FFFFFF", "000000", "EEECE1", "1F497D", "4F81BD", "C0504D", "9BBB59", "8064A2", "4BACC6", "F79646", "0000FF", "800080"]
        try:
            root = ET.fromstring(z.read("xl/theme/theme1.xml"))
            cs = root.find(".//" + q(A, "clrScheme"))
            order = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"]
            col = {}
            for ch in cs:
                tag = ch.tag.split("}")[1]
                e = ch[0]
                col[tag] = e.get("val") if e.tag.endswith("srgbClr") else e.get("lastClr", "000000")
            # chi so theme trong Excel: 0=lt1 1=dk1 2=lt2 3=dk2 4..9 accent
            self.c = [col["lt1"], col["dk1"], col["lt2"], col["dk2"]] + [col[o] for o in order[4:]]
            self.name = {"bg1": 0, "tx1": 1, "bg2": 2, "tx2": 3, "lt1": 0, "dk1": 1, "lt2": 2, "dk2": 3,
                         "accent1": 4, "accent2": 5, "accent3": 6, "accent4": 7, "accent5": 8, "accent6": 9,
                         "hlink": 10, "folHlink": 11}
        except Exception:
            self.name = {"bg1": 0, "tx1": 1, "bg2": 2, "tx2": 3, "accent1": 4, "accent2": 5, "accent3": 6,
                         "accent4": 7, "accent5": 8, "accent6": 9}

    def idx(self, i):
        return self.c[i] if 0 <= i < len(self.c) else "000000"


def tint_hex(h, tint):
    if not tint:
        return h
    r, g, b = int(h[0:2], 16) / 255, int(h[2:4], 16) / 255, int(h[4:6], 16) / 255
    hh, l, s = colorsys.rgb_to_hls(r, g, b)
    l = l * (1 + tint) if tint < 0 else l * (1 - tint) + tint
    r, g, b = colorsys.hls_to_rgb(hh, max(0, min(1, l)), s)
    return "%02X%02X%02X" % (round(r * 255), round(g * 255), round(b * 255))


def color_of(c, theme, default=None):
    """openpyxl Color -> '#RRGGBB' hoac default."""
    if c is None:
        return default
    try:
        t = c.type
        if t == "rgb" and isinstance(c.rgb, str):
            return "#" + c.rgb[-6:]
        if t == "theme":
            return "#" + tint_hex(theme.idx(c.theme), c.tint)
        if t == "indexed":
            v = COLOR_INDEX[c.indexed] if c.indexed < len(COLOR_INDEX) else "00000000"
            return "#" + v[-6:]
    except Exception:
        pass
    return default


def drawing_color(el, theme):
    """a:solidFill con (srgbClr/schemeClr...) -> '#RRGGBB'."""
    if el is None:
        return None
    for ch in el:
        tag = ch.tag.split("}")[1]
        if tag == "srgbClr":
            h = ch.get("val")
        elif tag == "schemeClr":
            n = ch.get("val")
            h = theme.idx(theme.name.get(n, 1)) if n in theme.name else "000000"
        elif tag == "sysClr":
            h = ch.get("lastClr", "000000")
        else:
            continue
        for m in ch:
            mt = m.tag.split("}")[1]
            v = int(m.get("val", "0")) / 100000
            if mt == "lumMod" or mt == "lumOff":
                pass
        lm = next((int(m.get("val")) / 100000 for m in ch if m.tag.endswith("lumMod")), None)
        lo = next((int(m.get("val")) / 100000 for m in ch if m.tag.endswith("lumOff")), 0)
        tn = next((int(m.get("val")) / 100000 for m in ch if m.tag.endswith("}tint")), None)
        sh = next((int(m.get("val")) / 100000 for m in ch if m.tag.endswith("}shade")), None)
        if lm is not None:
            r, g, b = int(h[0:2], 16) / 255, int(h[2:4], 16) / 255, int(h[4:6], 16) / 255
            hh, l, s = colorsys.rgb_to_hls(r, g, b)
            l = max(0, min(1, l * lm + lo))
            r, g, b = colorsys.hls_to_rgb(hh, l, s)
            h = "%02X%02X%02X" % (round(r * 255), round(g * 255), round(b * 255))
        elif tn is not None:
            h = tint_hex(h, -(1 - tn))
        elif sh is not None:
            h = tint_hex(h, -(1 - sh))
        return "#" + h
    return None


# ------------------------------------------------------------------ dinh dang so
_DT = re.compile(r"(yyyy|yy|mmmm|mmm|mm|m|dd|d|hh|h|ss|s|AM/PM|am/pm)", re.I)
MONTHS = ["Tháng 1", "Tháng 2", "Tháng 3", "Tháng 4", "Tháng 5", "Tháng 6", "Tháng 7", "Tháng 8", "Tháng 9", "Tháng 10", "Tháng 11", "Tháng 12"]


def fmt_date(v, nf):
    lits = []
    def keep(m):
        g = m.group(0)
        if g.startswith('"'): lits.append(g[1:-1])
        elif g.startswith("\\"): lits.append(g[1:])
        elif g.startswith("_"): lits.append(" ")
        elif g.startswith("*"): lits.append("")
        else: return ""
        return "\x00%d\x00" % (len(lits) - 1)
    pat = re.sub(r'"[^"]*"|\\.|_.|\*.|\[[^\]]*\]', keep, nf)
    out, pos = [], 0
    toks = list(_DT.finditer(pat))
    for i, m in enumerate(toks):
        out.append(pat[pos:m.start()])
        t = m.group(0).lower()
        prev_h = i > 0 and toks[i - 1].group(0).lower() in ("h", "hh")
        next_s = i + 1 < len(toks) and toks[i + 1].group(0).lower() in ("s", "ss")
        if t in ("m", "mm") and (prev_h or next_s):
            out.append("%02d" % v.minute if t == "mm" else str(v.minute))
        elif t == "yyyy": out.append("%04d" % v.year)
        elif t == "yy": out.append("%02d" % (v.year % 100))
        elif t == "mmmm": out.append(MONTHS[v.month - 1])
        elif t == "mmm": out.append("Th" + str(v.month))
        elif t == "mm": out.append("%02d" % v.month)
        elif t == "m": out.append(str(v.month))
        elif t == "dd": out.append("%02d" % v.day)
        elif t == "d": out.append(str(v.day))
        elif t == "hh": out.append("%02d" % v.hour)
        elif t == "h": out.append(str(v.hour))
        elif t == "ss": out.append("%02d" % v.second)
        elif t == "s": out.append(str(v.second))
        else: out.append("SA" if v.hour < 12 else "CH")
        pos = m.end()
    out.append(pat[pos:])
    r = "".join(out).replace(";", "")
    return re.sub("\x00(\\d+)\x00", lambda m: lits[int(m.group(1))], r)


def fmt_value(v, nf):
    if v is None or v == "":
        return ""
    nf = nf or "General"
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, (dt.datetime, dt.date)):
        if not isinstance(v, dt.datetime):
            v = dt.datetime(v.year, v.month, v.day)
        if nf in ("mm-dd-yy", "m/d/yy", "m/d/yyyy", "mm-dd-yy;@") or nf == "General" or not _DT.search(nf):
            return v.strftime("%d/%m/%Y")
        return fmt_date(v, nf.split(";")[0])
    if isinstance(v, dt.time):
        return v.strftime("%H:%M")
    if isinstance(v, dt.timedelta):
        s = int(v.total_seconds()); return "%d:%02d" % (s // 3600, s % 3600 // 60)
    if not isinstance(v, (int, float)):
        return str(v).replace("\r", "")
    secs = nf.split(";")
    sec = secs[0]
    neg = v < 0
    if neg and len(secs) > 1:
        sec = secs[1]; v = -v
    elif v == 0 and len(secs) > 2:
        sec = secs[2]
    s0 = re.sub(r'\[(?:\$[^\]]*|[A-Za-z]+\d*|<[^\]]*|>[^\]]*)\]', "", sec)
    if sec == "" and len(secs) > 1:
        return ""
    if s0.strip() in ("", "General", "@"):
        if float(v).is_integer() and abs(v) < 1e15:
            r = str(int(v))
        else:
            r = ("%.6g" % v) if abs(v) < 1e6 else ("%.1f" % v)
        return r
    pct = "%" in re.sub(r'"[^"]*"', "", s0)
    if pct:
        v = v * 100
    m = re.search(r'[#0?][#0?,]*(?:\.[0#?]+)?', re.sub(r'"[^"]*"', lambda x: "\0" * len(x.group(0)), s0))
    if not m:
        lit = re.sub(r'"([^"]*)"', r"\1", s0)
        return lit.replace("\\", "")
    numpat = s0[m.start():m.end()]
    pre = s0[:m.start()]
    post = s0[m.end():]
    dec = len(numpat.split(".")[1]) if "." in numpat else 0
    # dau phay cuoi = chia 1000
    tail = re.search(r",+$", numpat.split(".")[0] if "." not in numpat else "")
    scale = 0
    core = numpat
    if "." not in numpat:
        t = re.search(r",+$", numpat)
        if t:
            scale = len(t.group(0)); core = numpat[:-scale]
    v = v / (1000 ** scale) if scale else v
    thou = "," in core
    num = f"{abs(v) if (neg and len(secs) > 1) else v:,.{dec}f}" if thou else f"{abs(v) if (neg and len(secs) > 1) else v:.{dec}f}"
    # padding 0 phan nguyen
    ints = core.split(".")[0].replace(",", "")
    minint = ints.count("0")
    if minint == 0 and num.startswith("0") and dec:
        num = num[1:] if abs(v) < 1 else num
    clean = lambda t: re.sub(r'\\(.)', r"\1", re.sub(r'"([^"]*)"', r"\1", re.sub(r"_.|\*.", "", t)))
    out = clean(pre) + num + clean(post)
    if neg and len(secs) == 1 and v != 0:
        out = "-" + out if not out.startswith("-") else out
    return out.replace("%%", "%")


# ------------------------------------------------------------------ bieu thuc (dinh dang co dieu kien)
class Err(Exception):
    pass


TOK = re.compile(r'\s*(?:(?P<num>\d+\.?\d*(?:[eE][+-]?\d+)?)|(?P<str>"(?:[^"]|"")*")|(?P<ref>\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)|(?P<fn>[A-Za-z_][A-Za-z0-9_.]*)\s*\(|(?P<id>[A-Za-z_][A-Za-z0-9_.]*)|(?P<op><>|<=|>=|[-+*/&=<>(),^%]))')


def tokenize(s):
    pos, out = 0, []
    s = s.strip()
    while pos < len(s):
        m = TOK.match(s, pos)
        if not m or m.end() == pos:
            raise Err("tok " + s[pos:pos + 10])
        pos = m.end()
        k = m.lastgroup
        out.append((k, m.group(k)))
    return out


def _cmp_key(v):
    if v is None: return (0, 0)
    if isinstance(v, bool): return (3, v)
    if isinstance(v, (int, float)): return (0, v)
    return (1, str(v).lower())


def _norm(v):
    if isinstance(v, (dt.datetime, dt.date)):
        d = v if isinstance(v, dt.datetime) else dt.datetime(v.year, v.month, v.day)
        return (d - dt.datetime(1899, 12, 30)).total_seconds() / 86400
    return v


def compare(a, op, b):
    a, b = _norm(a), _norm(b)
    if a is None: a = "" if isinstance(b, str) else 0
    if b is None: b = "" if isinstance(a, str) else 0
    ka, kb = _cmp_key(a), _cmp_key(b)
    if op == "=": return ka == kb
    if op == "<>": return ka != kb
    if ka[0] != kb[0]:
        less = ka[0] < kb[0]
    else:
        less = ka[1] < kb[1]
    eq = ka == kb
    return {"<": less and not eq, ">": (not less) and not eq, "<=": less or eq, ">=": (not less) or eq}[op]


def is_err(v):
    return isinstance(v, str) and v.startswith("#") and (v.endswith("!") or v.endswith("?") or v in ("#N/A", "#NUM!", "#NAME?"))


class Expr:
    def __init__(self, text, get, base):
        self.t = tokenize(text.lstrip("="))
        self.i = 0
        self.get = get       # get(r,c)
        self.base = base     # (r0,c0) goc tham chieu tuong doi cua cf, (dr,dc) offset duoc cong khi goi

    def peek(self): return self.t[self.i] if self.i < len(self.t) else (None, None)

    def eat(self, v=None):
        k = self.t[self.i] if self.i < len(self.t) else (None, None)
        if v is not None and k[1] != v: raise Err("expect " + v)
        self.i += 1
        return k

    def run(self, dr, dc):
        self.dr, self.dc = dr, dc
        self.i = 0
        v = self.cmp()
        if self.i != len(self.t): raise Err("trailing")
        return v

    def cmp(self):
        a = self.concat()
        while self.peek()[0] == "op" and self.peek()[1] in ("=", "<>", "<", ">", "<=", ">="):
            op = self.eat()[1]; b = self.concat()
            if is_err(a) or is_err(b): a = "#VALUE!"
            else: a = compare(a, op, b)
        return a

    def concat(self):
        a = self.add()
        while self.peek() == ("op", "&"):
            self.eat(); b = self.add()
            a = ("" if a is None else str(a)) + ("" if b is None else str(b))
        return a

    def add(self):
        a = self.mul()
        while self.peek()[0] == "op" and self.peek()[1] in "+-":
            op = self.eat()[1]; b = self.mul()
            a, b = _num(a), _num(b)
            a = a + b if op == "+" else a - b
        return a

    def mul(self):
        a = self.un()
        while self.peek()[0] == "op" and self.peek()[1] in ("*", "/"):
            op = self.eat()[1]; b = self.un()
            a, b = _num(a), _num(b)
            if op == "/" and b == 0: return "#DIV/0!"
            a = a * b if op == "*" else a / b
        return a

    def un(self):
        if self.peek() == ("op", "-"):
            self.eat(); return -_num(self.un())
        if self.peek() == ("op", "+"):
            self.eat(); return self.un()
        return self.atom()

    def rng(self, ref):
        parts = ref.replace("$", "").split(":")
        def rc(p):
            m = re.match(r"([A-Za-z]+)(\d+)", p)
            return int(m.group(2)), CI(m.group(1).upper())
        a = rc(parts[0]); b = rc(parts[-1])
        return a, b, ("$" in ref)

    def ref_abs(self, ref, which):
        # xu ly tuong doi/tuyet doi theo tung thanh phan
        m = re.match(r"(\$?)([A-Za-z]+)(\$?)(\d+)", ref)
        ca, col, ra, row = m.groups()
        c = CI(col.upper()); r = int(row)
        if not ca: c += self.dc
        if not ra: r += self.dr
        return r, c

    def atom(self):
        k, v = self.eat()
        if k == "num":
            x = float(v)
            if self.peek() == ("op", "%"): self.eat(); x /= 100
            return x
        if k == "str": return v[1:-1].replace('""', '"')
        if k == "ref":
            if ":" in v:
                a, b = v.split(":")
                r1, c1 = self.ref_abs(a, 0); r2, c2 = self.ref_abs(b, 1)
                return [self.get(r, c) for r in range(min(r1, r2), max(r1, r2) + 1) for c in range(min(c1, c2), max(c1, c2) + 1)]
            r, c = self.ref_abs(v, 0)
            return self.get(r, c)
        if k == "id":
            u = v.upper()
            if u == "TRUE": return True
            if u == "FALSE": return False
            raise Err("id " + v)
        if k == "op" and v == "(":
            x = self.cmp(); self.eat(")"); return x
        if k == "fn":
            args = []
            if self.peek() != ("op", ")"):
                args.append(self.cmp())
                while self.peek() == ("op", ","):
                    self.eat(); args.append(self.cmp())
            self.eat(")")
            return self.call(v.upper(), args)
        raise Err("atom")

    def call(self, f, a):
        flat = lambda x: x if isinstance(x, list) else [x]
        if f == "AND": return all(bool(_num(x)) for g in a for x in flat(g) if x is not None)
        if f == "OR": return any(bool(_num(x)) for g in a for x in flat(g) if x is not None)
        if f == "NOT": return not bool(a[0])
        if f == "IF": return a[1] if a[0] else (a[2] if len(a) > 2 else False)
        if f == "ISNUMBER": return isinstance(_norm(a[0]), (int, float)) and not isinstance(a[0], bool)
        if f == "ISTEXT": return isinstance(a[0], str) and not is_err(a[0])
        if f == "ISBLANK": return a[0] is None or a[0] == ""
        if f == "ISERROR": return is_err(a[0])
        if f == "ISNA": return a[0] == "#N/A"
        if f == "ISERR": return is_err(a[0]) and a[0] != "#N/A"
        if f in ("SEARCH", "FIND"):
            hay = "" if a[1] is None else str(a[1]); nd = "" if a[0] is None else str(a[0])
            i = hay.lower().find(nd.lower()) if f == "SEARCH" else hay.find(nd)
            return "#VALUE!" if i < 0 else i + 1
        if f == "LEN": return len("" if a[0] is None else str(a[0]))
        if f == "LEFT": return ("" if a[0] is None else str(a[0]))[:int(a[1]) if len(a) > 1 else 1]
        if f == "RIGHT": s = "" if a[0] is None else str(a[0]); n = int(a[1]) if len(a) > 1 else 1; return s[-n:] if n else ""
        if f == "COUNT": return sum(1 for g in a for x in flat(g) if isinstance(_norm(x), (int, float)) and not isinstance(x, bool))
        if f == "COUNTA": return sum(1 for g in a for x in flat(g) if x not in (None, ""))
        if f == "SUM": return sum(_norm(x) for g in a for x in flat(g) if isinstance(_norm(x), (int, float)))
        if f == "ABS": return abs(_num(a[0]))
        if f == "MOD": return _num(a[0]) % _num(a[1])
        if f == "ROUND": return round(_num(a[0]), int(a[1]))
        if f in ("MAX", "MIN"):
            xs = [_norm(x) for g in a for x in flat(g) if isinstance(_norm(x), (int, float))]
            return (max if f == "MAX" else min)(xs) if xs else 0
        if f == "ROW": return self.dr
        if f == "TRIM": return str(a[0]).strip()
        if f == "UPPER": return str(a[0]).upper()
        if f == "LOWER": return str(a[0]).lower()
        if f == "TODAY": return _norm(dt.datetime.now())
        raise Err("fn " + f)


def _num(x):
    x = _norm(x)
    if x is None or x == "": return 0
    if isinstance(x, bool): return int(x)
    if isinstance(x, (int, float)): return x
    try: return float(x)
    except Exception: raise Err("num")


# ------------------------------------------------------------------ doc sheet
def parse_area(s):
    if not s: return None
    s = s.split(",")[0]
    rng = s.rsplit("!", 1)[-1].replace("$", "")
    m = re.match(r"([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$", rng)
    if not m: return None
    c1, r1 = CI(m.group(1)), int(m.group(2))
    c2 = CI(m.group(3)) if m.group(3) else c1
    r2 = int(m.group(4)) if m.group(4) else r1
    return c1, r1, c2, r2


def load_dxfs(z, theme):
    out = []
    try:
        root = ET.fromstring(z.read("xl/styles.xml"))
    except Exception:
        return out
    dx = root.find(q(M, "dxfs"))
    if dx is None: return out
    def col(el):
        if el is None: return None
        if el.get("rgb"): return "#" + el.get("rgb")[-6:]
        if el.get("theme") is not None: return "#" + tint_hex(theme.idx(int(el.get("theme"))), float(el.get("tint", 0)))
        if el.get("indexed") is not None:
            i = int(el.get("indexed")); return "#" + (COLOR_INDEX[i] if i < len(COLOR_INDEX) else "00000000")[-6:]
        return None
    for d in dx:
        r = {"bg": None, "fg": None, "b": None, "i": None}
        f = d.find(q(M, "font"))
        if f is not None:
            r["fg"] = col(f.find(q(M, "color")))
            if f.find(q(M, "b")) is not None: r["b"] = f.find(q(M, "b")).get("val", "1") != "0"
            if f.find(q(M, "i")) is not None: r["i"] = f.find(q(M, "i")).get("val", "1") != "0"
        fl = d.find(q(M, "fill"))
        if fl is not None:
            pf = fl.find(q(M, "patternFill"))
            if pf is not None:
                r["bg"] = col(pf.find(q(M, "bgColor"))) or col(pf.find(q(M, "fgColor")))
        out.append(r)
    return out


def rels_of(z, part):
    d, f = part.rsplit("/", 1)
    p = f"{d}/_rels/{f}.rels"
    out = {}
    if p in z.namelist():
        for r in ET.fromstring(z.read(p)):
            t = r.get("Target")
            if r.get("TargetMode") == "External":
                continue
            if t.startswith("/"): t = t[1:]
            else:
                parts = (d + "/" + t).split("/")
                st = []
                for x in parts:
                    if x == "..": st.pop()
                    elif x != ".": st.append(x)
                t = "/".join(st)
            out[r.get("Id")] = (r.get("Type").rsplit("/", 1)[-1], t)
    return out


def default_mdw(z):
    """Do rong 1 chu so cua font mac dinh workbook (px) - quyet dinh do rong cot."""
    try:
        root = ET.fromstring(z.read("xl/styles.xml"))
        f = root.find(q(M, "fonts"))[0]
        name = (f.find(q(M, "name")).get("val") or "").lower()
        sz = float(f.find(q(M, "sz")).get("val"))
        ratio = 0.5 if "times" in name else (0.507 if "calibri" in name else (0.556 if any(k in name for k in ("arial", "tahoma", "verdana", "segoe")) else 0.52))
        return max(5, round(sz * 96 / 72 * ratio))
    except Exception:
        return 7


class SheetGeo:
    def __init__(self, root, area, mdw=7):
        self.mdw = mdw
        sf = root.find(q(M, "sheetFormatPr"))
        self.drh = float(sf.get("defaultRowHeight", "15")) if sf is not None else 15.0
        dcw = sf.get("defaultColWidth") if sf is not None else None
        base = float(sf.get("baseColWidth", "8")) if sf is not None else 8
        self.dcw = float(dcw) if dcw else (base * mdw + 5) / mdw
        self.cols = {}
        cs = root.find(q(M, "cols"))
        if cs is not None:
            for c in cs:
                w = float(c.get("width", self.dcw))
                hid = c.get("hidden") in ("1", "true")
                for i in range(int(c.get("min")), min(int(c.get("max")), 16384) + 1):
                    if area is None or area[0] - 1 <= i <= area[2] + 1:
                        self.cols[i] = 0 if hid else w
        self.rows = {}
        sd = root.find(q(M, "sheetData"))
        for r in sd:
            ri = int(r.get("r"))
            if area is not None and not (area[1] - 1 <= ri <= area[3] + 1):
                continue
            hid = r.get("hidden") in ("1", "true")
            self.rows[ri] = (0 if hid else (float(r.get("ht")) if r.get("ht") else self.drh))
        self.merges = []
        mc = root.find(q(M, "mergeCells"))
        if mc is not None:
            for m in mc:
                a = parse_area(m.get("ref"))
                if a: self.merges.append(a)

    def colpx(self, c):
        w = self.cols.get(c, self.dcw)
        return 0 if w == 0 else max(1, round(w * self.mdw))

    def rowpx(self, r):
        return self.rows.get(r, self.drh) * 96 / 72


# ------------------------------------------------------------------ bieu do
def nice_ticks(lo, hi, n=5):
    if hi == lo:
        hi = lo + 1
    span = hi - lo
    step = 10 ** math.floor(math.log10(span / n))
    for m in (1, 2, 2.5, 5, 10):
        if span / (step * m) <= n:
            step *= m
            break
    a = math.floor(lo / step + 1e-9) * step
    b = math.ceil(hi / step - 1e-9) * step
    ticks, v = [], a
    while v <= b + step * 1e-6:
        ticks.append(round(v, 10)); v += step
    return ticks


def short_num(v, code=None):
    if code and code != "General":
        try: return fmt_value(v, code)
        except Exception: pass
    if abs(v) >= 1000 and float(v).is_integer(): return f"{int(v):,}"
    return ("%.3g" % v) if abs(v) < 1000 else f"{v:,.0f}"


class ChartRenderer:
    DEF = ["4F81BD", "C0504D", "9BBB59", "8064A2", "4BACC6", "F79646"]

    def __init__(self, theme):
        self.theme = theme

    def txt(self, el, default_sz=9):
        """Lay font size (px) va mau tu c:txPr."""
        sz, col, b = default_sz, "#404040", False
        if el is not None:
            rp = el.find(".//" + q(A, "defRPr"))
            if rp is not None:
                if rp.get("sz"): sz = int(rp.get("sz")) / 100
                b = rp.get("b") == "1"
                c = drawing_color(rp.find(q(A, "solidFill")), self.theme)
                if c: col = c
        return sz * 96 / 72, col, b

    def rich(self, t):
        if t is None: return ""
        return "".join(x.text or "" for x in t.iter(q(A, "t")))

    def series(self, ser):
        name = ""
        tx = ser.find(q(C, "tx"))
        if tx is not None:
            v = tx.find(".//" + q(C, "v"))
            name = v.text if v is not None else ""
        def pts(tag):
            e = ser.find(q(C, tag))
            if e is None: return [], None
            cache = e.find(".//" + q(C, "strCache")) or e.find(".//" + q(C, "numCache"))
            if cache is None: return [], None
            code = cache.find(q(C, "formatCode"))
            n = int(cache.find(q(C, "ptCount")).get("val")) if cache.find(q(C, "ptCount")) is not None else 0
            vals = [None] * n
            pf = {}
            for p in cache.findall(q(C, "pt")):
                i = int(p.get("idx")); v = p.find(q(C, "v"))
                if p.get("formatCode"): pf[i] = p.get("formatCode")
                if i < n and v is not None:
                    try: vals[i] = float(v.text) if cache.tag.endswith("numCache") else v.text
                    except Exception: vals[i] = v.text
            self._pf = pf
            return vals, (code.text if code is not None else None)
        cat, ccode = pts("cat")
        val, vcode = pts("val")
        pfmt = dict(self._pf)
        col = drawing_color((ser.find(q(C, "spPr")) or ET.Element("x")).find(q(A, "solidFill")), self.theme)
        if col is None:
            ln = ser.find(q(C, "spPr"))
            if ln is not None:
                lc = ln.find(q(A, "ln"))
                if lc is not None: col = drawing_color(lc.find(q(A, "solidFill")), self.theme)
        dpt = {}
        for d in ser.findall(q(C, "dPt")):
            sp = d.find(q(C, "spPr"))
            c2 = drawing_color(sp.find(q(A, "solidFill")), self.theme) if sp is not None else None
            if c2: dpt[int(d.find(q(C, "idx")).get("val"))] = c2
        dl = ser.find(q(C, "dLbls"))
        show = False; pos = None; lcode = None
        if dl is not None:
            sv = dl.find(q(C, "showVal"))
            show = sv is not None and sv.get("val", "1") != "0"
            p = dl.find(q(C, "dLblPos")); pos = p.get("val") if p is not None else None
            nf = dl.find(q(C, "numFmt")); lcode = nf.get("formatCode") if nf is not None else None
        smooth = ser.find(q(C, "smooth"))
        mk = ser.find(q(C, "marker"))
        mkn = mk.find(q(C, "symbol")).get("val") if mk is not None and mk.find(q(C, "symbol")) is not None else None
        lw = 2.25
        sp = ser.find(q(C, "spPr"))
        if sp is not None and sp.find(q(A, "ln")) is not None and sp.find(q(A, "ln")).get("w"):
            lw = int(sp.find(q(A, "ln")).get("w")) / 12700 * 96 / 72
        return dict(name=name, cat=cat, ccode=ccode, val=val, vcode=vcode, color=col, dpt=dpt, show=show, pos=pos,
                    lcode=lcode or vcode, pfmt=pfmt, marker=mkn, lw=lw, dl=dl)

    def render(self, xml, w, h):
        root = ET.fromstring(xml)
        ch = root.find(q(C, "chart"))
        pa = ch.find(q(C, "plotArea"))
        w, h = max(40, int(w)), max(40, int(h))
        parts = []
        # nen
        cs = root.find(q(C, "spPr"))
        bg = drawing_color(cs.find(q(A, "solidFill")), self.theme) if cs is not None else None
        parts.append(f'<rect width="{w}" height="{h}" fill="{bg or "#fff"}"/>')
        # tieu de
        title = ch.find(q(C, "title"))
        top = 6
        if title is not None and ch.find(q(C, "autoTitleDeleted")) is not None and ch.find(q(C, "autoTitleDeleted")).get("val") == "1" and not title.findall(".//" + q(A, "t")):
            title = None
        if title is not None:
            tt = self.rich(title)
            if tt.strip():
                fs, col, b = self.txt(title.find(q(C, "txPr")) if title.find(q(C, "txPr")) is not None else title.find(".//" + q(A, "pPr")), 14)
                rp = title.find(".//" + q(A, "rPr"))
                if rp is not None and rp.get("sz"): fs = int(rp.get("sz")) / 100 * 96 / 72
                if rp is not None: b = rp.get("b") == "1"
                parts.append(f'<text x="{w/2}" y="{top+fs}" text-anchor="middle" font-size="{fs:.1f}" font-weight="{700 if b else 400}" fill="{col}">{esc(tt)}</text>')
                top += fs + 8
        # nhom bieu do
        groups = []
        for g in pa:
            tag = g.tag.split("}")[1]
            if tag in ("barChart", "lineChart", "areaChart"):
                axids = [a.get("val") for a in g.findall(q(C, "axId"))]
                sers = [self.series(s) for s in g.findall(q(C, "ser"))]
                info = dict(kind=tag, axids=axids, sers=sers,
                            dir=(g.find(q(C, "barDir")).get("val") if g.find(q(C, "barDir")) is not None else "col"),
                            grp=(g.find(q(C, "grouping")).get("val") if g.find(q(C, "grouping")) is not None else "clustered"),
                            gap=int(g.find(q(C, "gapWidth")).get("val")) if g.find(q(C, "gapWidth")) is not None else 150,
                            overlap=int(g.find(q(C, "overlap")).get("val")) if g.find(q(C, "overlap")) is not None else 0)
                groups.append(info)
        if not groups:
            return None
        # truc
        valaxes = {}
        catax = None
        for ax in pa:
            tag = ax.tag.split("}")[1]
            if tag in ("valAx", "catAx", "dateAx"):
                aid = ax.find(q(C, "axId")).get("val")
                sc = ax.find(q(C, "scaling"))
                mn = sc.find(q(C, "min")) if sc is not None else None
                mx = sc.find(q(C, "max")) if sc is not None else None
                dele = ax.find(q(C, "delete"))
                nf = ax.find(q(C, "numFmt"))
                pos = ax.find(q(C, "axPos")).get("val") if ax.find(q(C, "axPos")) is not None else "l"
                info = dict(id=aid, min=float(mn.get("val")) if mn is not None else None,
                            max=float(mx.get("val")) if mx is not None else None,
                            deleted=dele is not None and dele.get("val", "1") != "0",
                            fmt=nf.get("formatCode") if nf is not None else None,
                            grid=ax.find(q(C, "majorGridlines")) is not None, pos=pos,
                            crosses=(ax.find(q(C, "crosses")).get("val") if ax.find(q(C, "crosses")) is not None else "autoZero"),
                            tx=self.txt(ax.find(q(C, "txPr"))), title=self.rich(ax.find(q(C, "title"))),
                            rot=ax.find(".//" + q(A, "bodyPr")).get("rot") if ax.find(".//" + q(A, "bodyPr")) is not None else None)
                if tag == "valAx": valaxes[aid] = info
                elif catax is None: catax = info
        # legend
        lg = ch.find(q(C, "legend"))
        legpos = None
        if lg is not None:
            lp = lg.find(q(C, "legendPos"))
            legpos = lp.get("val") if lp is not None else "r"
        allsers = [(gi, s) for gi, g in enumerate(groups) for s in g["sers"]]
        # mau mac dinh
        k = 0
        for g in groups:
            for s in g["sers"]:
                if not s["color"]:
                    s["color"] = "#" + self.DEF[k % 6]
                k += 1
        horiz = groups[0]["kind"] == "barChart" and groups[0]["dir"] == "bar"
        # nhan truc phan loai
        cats = max((s["cat"] for _, s in allsers), key=len, default=[])
        ccode = next((s["ccode"] for _, s in allsers if s["ccode"]), None)
        def catlabel(x):
            if isinstance(x, float):
                if ccode and re.search(r"[dmy]", ccode, re.I) and 30000 < x < 80000:
                    return fmt_value(dt.datetime(1899, 12, 30) + dt.timedelta(days=x), ccode)
                return short_num(x, ccode)
            return "" if x is None else str(x)
        labels = [catlabel(x) for x in cats]
        n = max(len(labels), max((len(s["val"]) for _, s in allsers), default=0))
        labels += [""] * (n - len(labels))
        # nhom truc gia tri (chinh / phu)
        prim = [g for g in groups if g["axids"] and g["axids"][-1] in valaxes and valaxes[g["axids"][-1]]["pos"] in ("l", "b") or True]
        ax_of = lambda g: valaxes.get(g["axids"][1] if len(g["axids"]) > 1 else g["axids"][0])
        first_ax = ax_of(groups[0])
        scales = {}
        for g in groups:
            ax = ax_of(g)
            key = ax["id"] if ax else "x"
            scales.setdefault(key, []).append(g)
        def extent(gs):
            lo, hi = 0, 0
            first = True
            for g in gs:
                if g["grp"] in ("stacked", "percentStacked") and g["kind"] != "lineChart":
                    for i in range(n):
                        pos = sum(max(0, (s["val"][i] if i < len(s["val"]) and isinstance(s["val"][i], (int, float)) else 0)) for s in g["sers"])
                        neg = sum(min(0, (s["val"][i] if i < len(s["val"]) and isinstance(s["val"][i], (int, float)) else 0)) for s in g["sers"])
                        hi = max(hi, pos); lo = min(lo, neg)
                else:
                    for s in g["sers"]:
                        for v in s["val"]:
                            if isinstance(v, (int, float)):
                                hi = max(hi, v); lo = min(lo, v)
            return lo, hi
        ticks = {}
        for key, gs in scales.items():
            lo, hi = extent(gs)
            ax = valaxes.get(key)
            if ax and ax["min"] is not None: lo = ax["min"]
            if ax and ax["max"] is not None: hi = ax["max"]
            if any(g["grp"] == "percentStacked" for g in gs): lo, hi = 0, 1
            t = nice_ticks(lo, hi) if not (ax and ax["min"] is not None and ax["max"] is not None and hi > lo) else nice_ticks(lo, hi)
            if ax and ax["max"] is not None: t = [x for x in t if x <= ax["max"] + 1e-9] or t
            if ax and ax["min"] is not None: t = [x for x in t if x >= ax["min"] - 1e-9] or t
            ticks[key] = t
        keys = list(scales.keys())
        # kich thuoc vung ve
        fs_cat = (catax["tx"][0] if catax else 9)
        fs_val = (first_ax["tx"][0] if first_ax else 9)
        left = 8 + (6 if (first_ax and first_ax["title"]) else 0)
        right = 8
        bottom = 8
        if legpos in ("b", "t"):
            bottom += 22 if legpos == "b" else 0
            if legpos == "t": top += 20
        if legpos == "r":
            right += 6 + max(len(s["name"]) for _, s in allsers) * 6 + 18
        if legpos == "l":
            left += 6 + max(len(s["name"]) for _, s in allsers) * 6 + 18
        lw_est = lambda t, code: max(len(short_num(x, code)) for x in t) * fs_val * 0.55 + 8
        vkey = keys[0]
        vax = valaxes.get(vkey)
        vlabel_w = 0 if (vax and vax["deleted"]) else lw_est(ticks[vkey], vax["fmt"] if vax else None)
        sec_w = 0
        if len(keys) > 1:
            sax = valaxes.get(keys[1])
            sec_w = 0 if (sax and sax["deleted"]) else lw_est(ticks[keys[1]], sax["fmt"] if sax else None)
        # xoay nhan danh muc neu dai
        maxlab = max((len(x) for x in labels), default=0)
        px0 = left + vlabel_w
        pw = w - px0 - right - sec_w
        slot = pw / max(1, n)
        rot = 0
        if not horiz and maxlab * fs_cat * 0.52 > slot * 0.95:
            rot = -45 if slot > fs_cat * 1.1 else -90
        cat_h = 0 if (catax and catax["deleted"]) else (fs_cat + 6 if rot == 0 else min(maxlab * fs_cat * 0.55 * (0.72 if rot == -45 else 1) + 8, h * 0.35))
        if horiz:
            cat_h = 0
            vlabel_w2 = max(len(x) for x in labels) * fs_cat * 0.55 + 8 if labels else 0
            px0 = left + vlabel_w2
            pw = w - px0 - right
        py0 = top + 4
        ph = h - py0 - bottom - cat_h - (fs_val + 4 if horiz else 0)
        if ph < 20 or pw < 20:
            return None
        if horiz:
            slot = ph / max(1, n)
        out = parts
        def yv(v, key):
            t = ticks[key]; lo, hi = t[0], t[-1]
            return py0 + ph - (v - lo) / (hi - lo if hi != lo else 1) * ph
        def xh(v, key):
            t = ticks[key]; lo, hi = t[0], t[-1]
            return px0 + (v - lo) / (hi - lo if hi != lo else 1) * pw
        # luoi + nhan truc gia tri
        vt = ticks[vkey]
        for tv in vt:
            if horiz:
                x = xh(tv, vkey)
                out.append(f'<line x1="{x:.1f}" x2="{x:.1f}" y1="{py0}" y2="{py0+ph}" stroke="#d9d9d9" stroke-width="1"/>')
                out.append(f'<text x="{x:.1f}" y="{py0+ph+fs_val+2:.1f}" text-anchor="middle" font-size="{fs_val:.1f}" fill="#595959">{esc(short_num(tv, vax["fmt"] if vax else None))}</text>')
            else:
                y = yv(tv, vkey)
                if vax is None or vax["grid"]:
                    out.append(f'<line x1="{px0}" x2="{px0+pw}" y1="{y:.1f}" y2="{y:.1f}" stroke="#d9d9d9" stroke-width="1"/>')
                if not (vax and vax["deleted"]):
                    out.append(f'<text x="{px0-5}" y="{y+fs_val*0.35:.1f}" text-anchor="end" font-size="{fs_val:.1f}" fill="#595959">{esc(short_num(tv, vax["fmt"] if vax else None))}</text>')
        if not horiz and len(keys) > 1:
            sax = valaxes.get(keys[1])
            if not (sax and sax["deleted"]):
                for tv in ticks[keys[1]]:
                    y = yv(tv, keys[1])
                    out.append(f'<text x="{px0+pw+5}" y="{y+fs_val*0.35:.1f}" font-size="{fs_val:.1f}" fill="#595959">{esc(short_num(tv, sax["fmt"] if sax else None))}</text>')
        # truc ngang
        zero_y = yv(0, vkey) if (not horiz and vt[0] <= 0 <= vt[-1]) else py0 + ph
        if not horiz:
            out.append(f'<line x1="{px0}" x2="{px0+pw}" y1="{zero_y:.1f}" y2="{zero_y:.1f}" stroke="#8c8c8c" stroke-width="1"/>')
        # ve nhom
        nb = sum(len(g["sers"]) for g in groups if g["kind"] == "barChart" and g["grp"] == "clustered")
        bar_idx = 0
        lab_out = []
        for g in groups:
            ax = ax_of(g); key = ax["id"] if ax else vkey
            if key not in ticks: key = vkey
            gs = g["sers"]
            if g["kind"] == "barChart":
                clustered = g["grp"] == "clustered"
                gap = g["gap"] / 100
                nser = len(gs) if clustered else 1
                bw = slot / (nser + gap) if clustered else slot / (1 + gap)
                ov = g["overlap"] / 100
                if clustered and nser > 1 and ov:
                    bw = slot / (nser - (nser - 1) * ov + gap)
                posacc = [0.0] * n; negacc = [0.0] * n
                for si, s in enumerate(gs):
                    for i in range(n):
                        v = s["val"][i] if i < len(s["val"]) else None
                        if not isinstance(v, (int, float)): continue
                        rawv = v
                        if g["grp"] == "percentStacked":
                            tot = sum(abs(t["val"][i]) for t in gs if i < len(t["val"]) and isinstance(t["val"][i], (int, float))) or 1
                            v = v / tot
                        base = 0
                        if not clustered:
                            if v >= 0: base = posacc[i]; posacc[i] += v
                            else: base = negacc[i]; negacc[i] += v
                        col = s["dpt"].get(i, s["color"])
                        if horiz:
                            cy = py0 + (n - 1 - i) * slot + slot / 2 if False else py0 + i * slot
                            if clustered: y = cy + slot / 2 - bw * nser / 2 + si * bw
                            else: y = cy + (slot - bw) / 2
                            x1 = xh(base, key); x2 = xh(base + v, key)
                            out.append(f'<rect x="{min(x1,x2):.1f}" y="{y:.1f}" width="{abs(x2-x1):.1f}" height="{bw:.1f}" fill="{col}"/>')
                            if s["show"]:
                                lt = short_num(rawv, s["pfmt"].get(i) or s["lcode"])
                                if clustered:
                                    lab_out.append(f'<text x="{max(x1,x2)+3:.1f}" y="{y+bw/2+3:.1f}" font-size="{fs_val:.1f}" fill="#404040">{esc(lt)}</text>')
                                else:
                                    lab_out.append(f'<text x="{(x1+x2)/2:.1f}" y="{y+bw/2+3:.1f}" text-anchor="middle" font-size="{fs_val:.1f}" fill="#fff">{esc(lt)}</text>')
                        else:
                            cx = px0 + i * slot
                            if clustered: x = cx + slot / 2 - bw * (nser - (nser - 1) * ov) / 2 + si * bw * (1 - ov)
                            else: x = cx + (slot - bw) / 2
                            y1 = yv(base, key); y2 = yv(base + v, key)
                            hh = abs(y2 - y1)
                            out.append(f'<rect x="{x:.1f}" y="{min(y1,y2):.1f}" width="{bw:.1f}" height="{max(hh,0.5):.1f}" fill="{col}"/>')
                            if s["show"] and v != 0:
                                if clustered and s["pos"] not in ("ctr", "inEnd", "inBase"):
                                    ly = min(y1, y2) - 3 if v >= 0 else max(y1, y2) + fs_val
                                    lab_out.append(f'<text x="{x+bw/2:.1f}" y="{ly:.1f}" text-anchor="middle" font-size="{fs_val:.1f}" fill="#404040">{esc(short_num(rawv, s["pfmt"].get(i) or s["lcode"]))}</text>')
                                else:
                                    if hh > fs_val:
                                        lab_out.append(f'<text x="{x+bw/2:.1f}" y="{(y1+y2)/2+fs_val*0.35:.1f}" text-anchor="middle" font-size="{fs_val:.1f}" fill="#fff">{esc(short_num(rawv, s["pfmt"].get(i) or s["lcode"]))}</text>')
            else:
                for s in gs:
                    pts = []
                    for i in range(n):
                        v = s["val"][i] if i < len(s["val"]) else None
                        if not isinstance(v, (int, float)): pts.append(None); continue
                        pts.append((px0 + i * slot + slot / 2, yv(v, key), v))
                    seg, path = [], ""
                    for p in pts:
                        if p is None:
                            seg = []; continue
                        path += ("L" if seg else "M") + f"{p[0]:.1f},{p[1]:.1f}"
                        seg.append(p)
                    if g["kind"] == "lineChart":
                        out.append(f'<path d="{path}" fill="none" stroke="{s["color"]}" stroke-width="{s["lw"]:.1f}" stroke-linejoin="round" stroke-linecap="round"/>')
                        if s["marker"] != "none":
                            for p in pts:
                                if p: out.append(f'<circle cx="{p[0]:.1f}" cy="{p[1]:.1f}" r="3.2" fill="{s["color"]}" stroke="#fff" stroke-width="0.8"/>')
                    else:
                        if pts and any(pts):
                            cp = [p for p in pts if p]
                            out.append(f'<path d="{path}L{cp[-1][0]:.1f},{zero_y:.1f}L{cp[0][0]:.1f},{zero_y:.1f}Z" fill="{s["color"]}" fill-opacity=".6"/>')
                    if s["show"]:
                        for p in pts:
                            if p: lab_out.append(f'<text x="{p[0]:.1f}" y="{p[1]-6:.1f}" text-anchor="middle" font-size="{fs_val:.1f}" fill="#404040">{esc(short_num(p[2], s["lcode"]))}</text>')
        out.extend(lab_out)
        # nhan danh muc
        if horiz:
            for i, lb in enumerate(labels):
                out.append(f'<text x="{px0-5}" y="{py0+i*slot+slot/2+fs_cat*0.35:.1f}" text-anchor="end" font-size="{fs_cat:.1f}" fill="#595959">{esc(lb)}</text>')
        elif not (catax and catax["deleted"]):
            step = 1
            if rot == 0 and maxlab * fs_cat * 0.52 > slot: step = math.ceil(maxlab * fs_cat * 0.52 / slot)
            for i, lb in enumerate(labels):
                if i % step: continue
                x = px0 + i * slot + slot / 2
                y = py0 + ph + fs_cat + 4
                if rot == 0:
                    out.append(f'<text x="{x:.1f}" y="{y:.1f}" text-anchor="middle" font-size="{fs_cat:.1f}" fill="#595959">{esc(lb)}</text>')
                else:
                    out.append(f'<text transform="translate({x+fs_cat*0.3:.1f},{py0+ph+6:.1f}) rotate({rot})" text-anchor="end" font-size="{fs_cat:.1f}" fill="#595959">{esc(lb)}</text>')
        # chu thich
        if lg is not None and not (lg.find(q(C, "delete")) is not None):
            ents = [(s["name"], s["color"], g["kind"] == "lineChart") for gi, g in enumerate(groups) for s in g["sers"]]
            lfs = 9 * 96 / 72
            tw = lambda t: len(t) * lfs * 0.52 + 26
            if legpos in ("b", "t"):
                rows, curw, cur = [], 0, []
                for e in ents:
                    wd = tw(e[0])
                    if cur and curw + wd > w - 16: rows.append(cur); cur, curw = [], 0
                    cur.append(e); curw += wd
                rows.append(cur)
                y = (h - 6 - (len(rows) - 1) * (lfs + 4) - lfs * 0.2) if legpos == "b" else top - 4 - len(rows) * 0
                if legpos == "t": y = (top - 14)
                for row in rows:
                    tot = sum(tw(e[0]) for e in row); x = (w - tot) / 2
                    for nm, col, isl in row:
                        if isl: out.append(f'<line x1="{x:.1f}" x2="{x+14:.1f}" y1="{y-3:.1f}" y2="{y-3:.1f}" stroke="{col}" stroke-width="2.5"/>')
                        else: out.append(f'<rect x="{x:.1f}" y="{y-lfs+2:.1f}" width="10" height="10" fill="{col}"/>')
                        out.append(f'<text x="{x+16:.1f}" y="{y:.1f}" font-size="{lfs:.1f}" fill="#595959">{esc(nm)}</text>')
                        x += tw(nm)
                    y += lfs + 4
            else:
                x0 = w - right + 6 if legpos == "r" else 6
                y = h / 2 - len(ents) * (lfs + 6) / 2
                for nm, col, isl in ents:
                    out.append(f'<rect x="{x0:.1f}" y="{y:.1f}" width="10" height="10" fill="{col}"/>')
                    out.append(f'<text x="{x0+16:.1f}" y="{y+9:.1f}" font-size="{lfs:.1f}" fill="#595959">{esc(nm)}</text>')
                    y += lfs + 6
        return f'<svg xmlns="http://www.w3.org/2000/svg" width="{w}" height="{h}" viewBox="0 0 {w} {h}" font-family="Calibri,Carlito,Arial,\'Liberation Sans\',sans-serif">' + "".join(out) + "</svg>"
