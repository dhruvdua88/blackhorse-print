"""Intermediate model: turn the utility's output sheets into statements, notes, tables and
signature blocks, with every printed cell carrying its source reference. Also number formatting
(Indian grouping, brackets, dash) and the units presentation."""
import datetime
import re
from collections import Counter
from decimal import Decimal, ROUND_HALF_UP

from bh_read import col_letter, ERR_RE

# ------------------------------------------------------------------ number formatting

def indian_group(digits):
    """'123456789' -> '12,34,56,789'"""
    if len(digits) <= 3:
        return digits
    head, tail = digits[:-3], digits[-3:]
    parts = []
    while len(head) > 2:
        parts.insert(0, head[-2:]); head = head[:-2]
    if head:
        parts.insert(0, head)
    return ",".join(parts) + "," + tail


def quant(x, dec):
    # 15 significant digits first, as Excel does before it rounds for display: 2847.8349999999996 shows as 2,847.84
    return Decimal(format(float(x), ".15g")).quantize(Decimal(1).scaleb(-dec), rounding=ROUND_HALF_UP)


def fmt_amount(x, dec=0, grouped=True, dash=True):
    """Negative in brackets, true nil as an en dash, Indian digit grouping. A non-zero amount that
    rounds to zero prints as 0 so that it is not mistaken for nil."""
    if x is None or x == "":
        return ""
    if dash and abs(x) < 1e-9:      # zero, or binary float residue of a sum that is zero (1.4e-14)
        return "–"
    q = quant(x, dec)
    s = f"{abs(q):f}"
    whole, _, frac = s.partition(".")
    if grouped:
        whole = indian_group(whole)
    out = whole + ("." + frac if dec else "")
    return f"({out})" if q < 0 else out


def fmt_info(fmt):
    """Excel number format -> (kind, decimals, grouped). kind: general/num/pct/date/text"""
    if not fmt or fmt == "General":
        return ("general", None, False)
    first = fmt.split(";")[0]
    f = re.sub(r'"[^"]*"|\[[^\]]*\]|\\.|_.|\*.', "", first)
    if "%" in f:
        m = re.search(r"\.(0+)", f)
        return ("pct", len(m.group(1)) if m else 0, False)
    if re.search(r"[dmyhs]", f, re.I) and not re.search(r"[0#]", f):
        return ("date", first, False)
    if "@" in f:
        return ("text", None, False)
    if not re.search(r"[0#]", f):
        return ("general", None, False)
    m = re.search(r"\.(0+)", f)
    return ("num", len(m.group(1)) if m else 0, "," in f)


def fmt_date(d, fmt):
    f = re.sub(r'"([^"]*)"', r"\1", re.sub(r"\[[^\]]*\]|;.*$", "", fmt)).replace("\\", "")
    def rep(m):
        t = m.group(0).lower()
        if t[0] == "d":
            return f"{d.day:02d}" if len(t) >= 2 else str(d.day)
        if t[0] == "y":
            return f"{d.year:04d}" if len(t) > 2 else f"{d.year % 100:02d}"
        return {1: str(d.month), 2: f"{d.month:02d}", 3: d.strftime("%b")}.get(len(t), d.strftime("%B"))
    return re.sub(r"d+|m+|y+", rep, f, flags=re.I).strip()


def excel_date(serial):
    return datetime.datetime(1899, 12, 30) + datetime.timedelta(days=float(serial))


# ------------------------------------------------------------------ model classes

class V:
    """One printed cell."""
    __slots__ = ("raw", "kind", "dec", "grouped", "fmt", "src", "bold", "italic", "align", "span",
                 "rowspan", "indent", "text", "formula", "col", "cend", "money", "r", "ci")

    def __init__(self):
        self.span = 1; self.rowspan = 1; self.indent = 0; self.money = False; self.text = ""; self.ci = 0

    @property
    def is_num(self):
        return self.kind in ("num", "pct", "general") and isinstance(self.raw, (int, float))


class Row:
    def __init__(self, r, items):
        self.r = r; self.items = items; self.kind = "line"; self.gap = False; self.cont = False

    def label(self):
        for it in self.items:
            if it.kind == "text":
                return it.text
        return ""


class Table:
    def __init__(self):
        self.head = []; self.body = []; self.starts = []; self.colkind = []; self.src_w = []
        self.face = False; self.wide_part = None


class Block:
    def __init__(self, kind, **kw):
        self.kind = kind          # heading | para | table | sign
        self.__dict__.update(kw)


class Section:
    def __init__(self, key, sheet, title):
        self.key = key; self.sheet = sheet; self.title = title
        self.blocks = []; self.head_lines = []; self.units = None; self.sign = None
        self.dropped_blank_zero = 0


UNITS_RE = re.compile(r"^\(?\s*(amounts?\s+)?(in\s+)?(rs\.?|₹|inr)\b.{0,22}\)?$|^\(\s*₹.{0,22}\)$", re.I)
SIGN_START = re.compile(r"^\s*(as per our (audit )?report|in terms of our (audit )?report)", re.I)
SIGN_ALT = re.compile(r"^\s*for and on behalf", re.I)
SEE_NOTES = re.compile(r"^\s*(see|the) accompanying notes", re.I)
TOTAL_RE = re.compile(r"^\s*(sub[\s-]*|grand\s+)?total\b", re.I)


def clean(s):
    return " ".join(str(s).replace("\xa0", " ").split())


def make_v(sh, r, c, cell, cols_set):
    v = V()
    v.r = r; v.col = c; v.src = sh.ref(r, c); v.formula = cell.formula
    v.bold = cell.bold; v.italic = cell.italic; v.align = cell.align; v.fmt = cell.fmt
    end = sh.merges.get((r, c))
    v.cend = c; v.rowspan = 1
    if end:
        v.cend = max([x for x in range(c, end[1] + 1) if x in cols_set] or [c])
        v.rowspan = end[0] - r + 1
    raw = cell.v
    v.raw = raw; v.dec = None; v.grouped = False
    if isinstance(raw, bool):
        v.kind = "text"; v.text = "Yes" if raw else "No"
    elif isinstance(raw, (int, float)):
        kind, dec, grouped = fmt_info(cell.fmt)
        if kind == "date" and not 1 <= raw < 80000:
            # a date-formatted zero (or a figure far outside any calendar) in an amount cell is a mis-set format, not a date
            # ponytail: an amount between 1 and 80,000 in a date-formatted cell still prints as a date; needs column context to tell apart
            v.kind = "num"; v.dec = 2; v.grouped = True
        elif kind == "date":
            v.kind = "date"; v.raw = excel_date(raw); v.dec = dec
        elif kind == "text":
            v.kind = "general"
        else:
            v.kind = kind; v.dec = dec; v.grouped = grouped
    elif isinstance(raw, (datetime.datetime, datetime.date)):
        kind, dec, _ = fmt_info(cell.fmt)
        v.kind = "date"; v.dec = dec if kind == "date" else "dd-mmm-yyyy"
    else:
        s = str(raw).replace("\xa0", " ")
        v.kind = "text"
        lead = len(s) - len(s.lstrip(" "))
        v.indent = lead + 3 * (cell.indent or 0)
        v.text = "\n".join(" ".join(p.split()) for p in s.strip().split("\n"))
    return v


def grid_rows(sh, r_from=None, r_to=None):
    """Visible rows of the print area as lists of V. Returns (rows, cols, hidden_nonzero)."""
    if sh.area:
        c0, r0, c1, r1 = sh.area
    else:
        rs = [k[0] for k in sh.cells]; cs = [k[1] for k in sh.cells]
        c0, r0, c1, r1 = min(cs), min(rs), max(cs), max(rs)
    cols = [c for c in range(c0, c1 + 1) if c not in sh.hidden_cols]
    cset = set(cols)
    by_row = {}
    for (r, c), cell in sh.cells.items():
        if r0 <= r <= r1 and c in cset:
            by_row.setdefault(r, []).append((c, cell))
    rows, hidden = [], []
    for r in range(r_from or r0, (r_to or r1) + 1):
        cells = sorted(by_row.get(r, []), key=lambda x: x[0])
        if r in sh.hidden_rows:
            nz = [(c, cell) for c, cell in cells if isinstance(cell.v, (int, float)) and not isinstance(cell.v, bool)
                  and abs(cell.v) >= 0.5 and fmt_info(cell.fmt)[0] == "num"]
            if nz:
                lab = next((clean(cell.v) for c, cell in cells if isinstance(cell.v, str) and cell.v.strip()), "")
                hidden.append((sh.ref(r, nz[0][0]), nz[0][1].v, lab))
            continue
        items = []
        for c, cell in cells:
            if (r, c) in sh.merge_child or cell.v is None:
                continue
            if isinstance(cell.v, str) and not cell.v.strip():
                continue
            items.append(make_v(sh, r, c, cell, cset))
        rows.append(Row(r, items))
    return rows, cols, hidden


def _units_like(v):
    return v.kind == "text" and len(v.text) < 34 and bool(UNITS_RE.match(v.text))


def extract(sh, key, title, faces=False):
    """Generic reader for one output sheet -> Section of heading / para / table / sign blocks."""
    rows, cols, hidden = grid_rows(sh)
    sec = Section(key, sh.name, title)
    sec.hidden_nonzero = hidden
    sec.cols = cols
    ncols = len(cols)
    numcol = cols[0]
    # signature block: from the audit-report line (or 'For and on behalf') to the end of the area
    sign_at = None
    for i, row in enumerate(rows):
        if any(it.kind == "text" and SIGN_START.match(it.text) for it in row.items):
            sign_at = i; break
    if sign_at is None:
        for i, row in enumerate(rows):
            if any(it.kind == "text" and SIGN_ALT.match(it.text) for it in row.items):
                sign_at = i
                # the auditor's "For <firm>" normally sits on the same row; keep the row
                break
    body_rows = rows if sign_at is None else rows[:sign_at]
    if sign_at is not None:
        srows = rows[sign_at:]
        while srows and not srows[-1].items:
            srows.pop()
        sec.sign = build_sign(sh, srows)

    table = None
    pending_gap = False
    started = False            # past the sheet's own title lines

    def close():
        nonlocal table
        if table is not None:
            tail = []
            # a bold caption left at the foot of a table is the title of whatever follows it
            while table.body and len(table.body[-1].items) == 1 and table.body[-1].items[0].kind == "text" \
                    and table.body[-1].items[0].bold and table.body[:-1]:
                tail.insert(0, table.body.pop())
            if table.body or table.head:
                finish_table(sh, table, cols)
                sec.blocks.append(Block("table", table=table))
            for row in tail:
                it = row.items[0]
                sec.blocks.append(Block("para", text=it.text, bold=True, italic=it.italic, marker=None,
                                        align=it.align, src=it.src, r=row.r, indent=it.indent, wide=False))
            table = None

    for row in body_rows:
        items = row.items
        if not items:
            pending_gap = True
            continue
        # rows with no caption and only nil amounts carry nothing; the utility leaves such
        # filler rows visible in the fixed asset schedule
        if all(it.kind != "text" for it in items) and all(it.is_num and it.raw == 0 for it in items) and len(items) > 1:
            sec.dropped_blank_zero += 1
            continue
        units = None
        core = items
        if len(items) >= 2 and _units_like(items[-1]) and items[-1].col > cols[len(cols) // 2]:
            units, core = items[-1], items[:-1]
        elif len(items) == 1 and _units_like(items[0]):
            if sec.units is None:
                sec.units = items[0].text
            if table is None:
                sec.blocks.append(Block("units", text=items[0].text, src=items[0].src))
                continue
        texts_only = all(it.kind in ("text", "date") for it in items)
        first = core[0] if core else None
        marker = first if (first is not None and first.col == numcol and not faces and len(core) >= 2
                           and (first.kind != "text" or len(first.text) <= 8)) else None
        rest = core[1:] if marker else core
        single = len(rest) == 1 and rest[0].kind == "text"
        t0 = rest[0] if rest else None
        wide = single and ((t0.cend - t0.col + 1) >= 0.6 * ncols or t0.align == "justify" or len(t0.text) > 95)
        # ---- heading
        if single and (marker or units) and (t0.bold or (marker and marker.is_num and not wide)):
            close()
            num = None
            if marker:
                num = marker.text if marker.kind == "text" else (
                    str(int(marker.raw)) if float(marker.raw).is_integer() else str(marker.raw))
            level = 1 if (num and re.fullmatch(r"\d+", num)) else 2
            sec.blocks.append(Block("heading", level=level, num=num, text=t0.text, src=t0.src,
                                    units=units.text if units else None, r=row.r))
            started = True; pending_gap = False
            continue
        if units is not None and not single:
            core = items; units = None; rest = core[1:] if marker else core   # units cell belongs to a table row
        # ---- paragraph
        if single and (wide or table is None or (marker and not t0.bold)):
            close()
            sec.blocks.append(Block("para", text=t0.text, bold=t0.bold, italic=t0.italic,
                                    marker=(marker.text if marker and marker.kind == "text" else
                                            (fmt_plain(marker) if marker else None)),
                                    align=t0.align, src=t0.src, r=row.r, indent=t0.indent, wide=wide))
            pending_gap = False
            continue
        # ---- table row
        is_head = (len(items) >= 2 and texts_only and all(it.bold for it in items)
                   and not SEE_NOTES.match(items[0].text or ""))
        if is_head and table is not None and table.body:
            close()
        if table is None:
            table = Table(); table.face = faces
        row.gap = pending_gap; pending_gap = False
        if is_head and not table.body:
            table.head.append(row)
        else:
            table.body.append(row)
    close()
    return sec


def fmt_plain(v):
    if v.kind == "text":
        return v.text
    if isinstance(v.raw, float) and v.raw.is_integer():
        return str(int(v.raw))
    return str(v.raw)


def finish_table(sh, t, cols):
    # the utility keeps an alternate copy of some header rows one row down (CWIP ageing): a header
    # row that only repeats the texts of the row above it is that copy and is not printed twice
    for i in range(len(t.head) - 1, 0, -1):
        above = {clean(it.text) for it in t.head[i - 1].items}
        if len(t.head[i].items) >= 2 and all(clean(it.text) in above for it in t.head[i].items):
            del t.head[i]
    allrows = t.head + t.body
    starts = sorted({it.col for row in allrows for it in row.items})
    t.starts = starts
    idx = {c: i for i, c in enumerate(starts)}
    n = len(starts)
    for row in allrows:
        for it in row.items:
            it.ci = idx[it.col]
            it.span = max(1, sum(1 for c in starts if it.col <= c <= it.cend))
        if len(row.items) == 1 and row.items[0].kind == "text" and row in t.body and row.items[0].ci == 0:
            row.items[0].span = n                        # caption rows run across the table
    # column kinds
    kinds = []
    for j in range(n):
        nums = sum(1 for row in t.body for it in row.items if it.ci == j and it.span == 1 and it.kind != "text")
        txts = sum(1 for row in t.body for it in row.items if it.ci == j and it.span == 1 and it.kind == "text"
                   and len(row.items) > 1)
        kinds.append("num" if nums and nums >= txts else "text")
    if kinds and kinds[0] == "text":
        kinds[0] = "label"
    for row in t.head:
        for it in row.items:
            if it.span == 1 and it.kind == "text" and re.fullmatch(r"notes?( no\.?)?", it.text.strip(), re.I) and it.ci:
                kinds[it.ci] = "note"
    t.colkind = kinds
    ends = starts[1:] + [max(cols) + 1]
    t.src_w = [sum(sh.width(c) for c in cols if starts[j] <= c < ends[j]) for j in range(n)]
    # a row that starts to the right of the caption column continues the row above it
    for row in t.body:
        row.cont = bool(kinds and kinds[0] == "label" and row.items and min(it.ci for it in row.items) > 0)
    # row kinds
    for row in t.body:
        nums = [it for it in row.items if it.kind != "text"]
        lab = row.label()
        if not nums:
            row.kind = "caption" if len(row.items) == 1 else "textrow"
            if len(row.items) == 1 and not row.items[0].bold:
                row.kind = "plain"
            if row.cont:
                row.kind = "textrow"
        elif TOTAL_RE.match(lab) or all(it.bold for it in nums if it.kind in ("num",)) and any(it.kind == "num" for it in nums):
            row.kind = "total"
    return t


def build_sign(sh, srows):
    """Signature block kept as the source grid: columns as the utility lays them out."""
    t = Table()
    rows = []
    blanks = 0
    for row in srows:
        if not row.items:
            blanks += 1
            continue
        if blanks and rows and not any(not r.items for r in rows) and len(rows) >= 2:
            rows.append(Row(row.r - 1, []))     # one signing gap: the first run of blank rows after the firm lines
        blanks = 0
        rows.append(row)
    starts = sorted({it.col for row in rows for it in row.items})
    # The last signatory sits at the right edge, as the board's own lines do. Where the utility
    # puts the place/date in a further right-aligned column that shares no row with the
    # signatory's column, the two are one column. Presentation only; no text is changed.
    if len(starts) >= 2:
        last, prev = starts[-1], starts[-2]
        in_last = [it for row in rows for it in row.items if it.col == last]
        if all(it.align == "right" for it in in_last) and not any(
                {last, prev} <= {it.col for it in row.items} for row in rows):
            for row in rows:
                for it in row.items:
                    if it.col == prev:
                        it.col = it.cend = last
            starts = sorted({it.col for row in rows for it in row.items})
    if len(starts) >= 3:
        for row in rows:
            for it in row.items:
                if it.col == starts[-1]:      # names and numeric DINs alike
                    it.align = "right"
    idx = {c: i for i, c in enumerate(starts)}
    for row in rows:
        for it in row.items:
            it.ci = idx[it.col]
            nxt = [x.col for x in row.items if x.col > it.col]
            lim = min(nxt) if nxt else 10 ** 6
            # unmerged text runs to the next filled cell of its row, as it does on screen
            it.span = max(1, sum(1 for c in starts if it.col <= c < lim))
    # right-aligned text hangs off its right edge and runs leftwards over the empty cells before it
    for row in rows:
        items = sorted(row.items, key=lambda x: x.ci)
        for i, it in enumerate(items):
            if it.kind == "text" and it.align == "right" and it.cend == it.col:
                prev = items[i - 1] if i else None
                if prev is not None and prev.cend == prev.col:
                    prev.span = 1
                start = (prev.ci + prev.span) if prev is not None else 0
                if start < it.ci:
                    it.span += it.ci - start; it.ci = start
    t.body = rows; t.starts = starts
    cols = [c for c in range(starts[0], (sh.area[2] if sh.area else starts[-1]) + 1) if c not in sh.hidden_cols] if starts else []
    ends = starts[1:] + [(max(cols) + 1) if cols else 0]
    t.src_w = [sum(sh.width(c) for c in cols if starts[j] <= c < ends[j]) for j in range(len(starts))]
    return t


# ------------------------------------------------------------------ formulas

REF_RE = re.compile(r"([A-Z]{1,3})(\d+)")
TERM_RE = re.compile(r"([+-]?)(?:SUM\(([^()]*)\)|SUBTOTAL\(10?9,([^()]*)\)|([A-Z]{1,3}\d+))", re.I)


def col_num(s):
    n = 0
    for ch in s:
        n = n * 26 + ord(ch) - 64
    return n


def parse_sum(formula):
    """Components of a plain same-sheet sum: [(sign, row, col)], or None when the formula is anything else."""
    if not formula or not formula.startswith("="):
        return None
    s = formula[1:].replace(" ", "").replace("$", "").lstrip("+")
    m = re.fullmatch(r"ROUND\((.*),-?\d+\)", s, re.I)
    if m:
        s = m.group(1)
    out, pos = [], 0
    for m in TERM_RE.finditer(s):
        if m.start() != pos:
            return None
        pos = m.end()
        sign = -1 if m.group(1) == "-" else 1
        args = m.group(2) if m.group(2) is not None else m.group(3)
        if args is not None:
            for a in args.split(","):
                mm = re.fullmatch(r"([A-Z]{1,3})(\d+)(?::([A-Z]{1,3})(\d+))?", a)
                if not mm:
                    return None
                c1, r1 = col_num(mm.group(1)), int(mm.group(2))
                c2, r2 = (col_num(mm.group(3)), int(mm.group(4))) if mm.group(3) else (c1, r1)
                if (r2 - r1 + 1) * (c2 - c1 + 1) > 5000:
                    return None
                for r in range(r1, r2 + 1):
                    for c in range(c1, c2 + 1):
                        out.append((sign, r, c))
        else:
            mm = REF_RE.fullmatch(m.group(4).upper())
            out.append((sign, int(mm.group(2)), col_num(mm.group(1))))
    if pos != len(s) or not out:
        return None
    return out


def round_cell(sh):
    """The sheet's rounding divisor, e.g. '$N$3' — the cell every amount formula divides by."""
    cnt = Counter()
    for cell in sh.cells.values():
        if cell.formula:
            for m in re.finditer(r"/(\$[A-Z]{1,3}\$\d+)", cell.formula):
                cnt[m.group(1)] += 1
    if not cnt:
        return None
    ref, n = cnt.most_common(1)[0]
    return ref if n >= 5 else None


NONMONEY_RE = re.compile(r"\bno\.? of|\bnumber|\bnos\b|\bqty|quantit|%|\brate\b|\bratios?\b|per share|\bunits?\b|"
                         r"\bdays\b|\btimes\b|face value|nominal|\bbasic\b|\bdiluted\b|earnings? per", re.I)
FC_HEAD_RE = re.compile(r"\bFC\b|foreign currenc", re.I)      # column headings only: "Amount in FC"; a row such as
#                                                                "Net loss on foreign currency transactions" is rupees


def formula_money(sh, r, c, rc, depth=0):
    cell = sh.cells.get((r, c))
    if cell is None or not cell.formula or rc is None:
        return None
    if "/" + rc in cell.formula:
        return True
    if depth > 3:
        return None
    comps = parse_sum(cell.formula)
    if comps:      # a divided sum, "(A+B)/$V$2", is not a plain sum: parse_sum declines it and the divisor test above decides
        for _, rr, cc in comps[:40]:
            if formula_money(sh, rr, cc, rc, depth + 1):
                return True
    return None


def mark_money(book, sections):
    """Decide which numeric cells are rupee amounts (and so follow the units presentation).
    Evidence first: a formula that divides by the sheet's own rounding cell. Otherwise captions.
    ponytail: caption keywords are a heuristic; every figure left unscaled is listed in the
    validation summary so a wrong call is visible."""
    unscaled = []
    for sec in sections:
        sh = book.sheets[sec.sheet]
        rc = round_cell(sh)
        for b in sec.blocks:
            if b.kind != "table":
                continue
            t = b.table
            heads = {}
            for row in t.head:
                for it in row.items:
                    for j in range(it.ci, it.ci + it.span):
                        heads[j] = heads.get(j, "") + " " + (it.text if it.kind == "text" else "")
            for row in t.body:
                lab = row.label()
                for it in row.items:
                    if it.kind != "num":
                        continue
                    fm = formula_money(sh, it.r, it.col, rc)
                    if fm:
                        it.money = True
                    elif NONMONEY_RE.search(heads.get(it.ci, "")) or NONMONEY_RE.search(lab) or FC_HEAD_RE.search(heads.get(it.ci, "")):
                        it.money = False
                        unscaled.append((it.src, lab, it.raw))
                    else:
                        it.money = True
    return unscaled


# ------------------------------------------------------------------ units presentation

INLINE_UNITS = re.compile(r"\(\s*(?:in\s+)?(?:rs\.?|₹|inr)\s*\)", re.I)

UNIT_MODES = {
    "rupees": (1, "(In Rs)"),
    "thousands": (1000, "(Rs in '000)"),
    "lakhs": (100000, "(Rs in lakhs)"),
}


def source_units(master, sections):
    """What the workbook itself presents: ('rupees'|'thousands'|'lakhs'|'other', caption)."""
    cap = next((s.units for s in sections if s.units), None) or str(master.get("round") or "")
    t = (str(master.get("round") or "") + " " + (cap or "")).lower()
    if "'000" in t or "thousand" in t:
        return "thousands", cap
    if "lac" in t or "lakh" in t:
        return "lakhs", cap
    if "crore" in t or "million" in t or "'00" in t or "hundred" in t:
        return "other", cap
    return "rupees", cap


def render_values(sections, scale=1, dec=None, src_caption=None, new_caption=None):
    """Fill .text on every cell. scale>1 presents rupee amounts in thousands/lakhs: each figure is
    rounded on its own from the full-rupee source value; totals are never re-added."""
    def one(it):
        if it.kind == "text":
            if new_caption and src_caption and clean(it.text) == clean(src_caption):
                it.text = new_caption
            elif new_caption and UNITS_RE.match(it.text or "") and len(it.text) < 34:
                it.text = new_caption
            return
        if it.kind == "date":
            it.text = fmt_date(it.raw, it.dec or "dd-mmm-yyyy")
        elif isinstance(it.raw, str):
            it.text = it.raw
        elif it.kind == "pct":
            it.text = fmt_amount(it.raw * 100, it.dec or 0, False, dash=False) + "%"
        elif it.kind == "general":
            x = it.raw
            it.text = str(int(x)) if float(x).is_integer() else f"{quant(x, 2):f}".rstrip("0").rstrip(".")
        elif it.money and scale != 1:
            it.text = fmt_amount(it.raw / scale if it.raw else it.raw, dec, True)
        else:
            it.text = fmt_amount(it.raw, it.dec or 0, True)

    for sec in sections:
        if new_caption and sec.units:
            sec.units = new_caption
        for b in sec.blocks:
            if b.kind == "table":
                for row in b.table.head + b.table.body:
                    for it in row.items:
                        one(it)
                    # a caption that carries its own "(In Rs)" follows the figures of its row
                    if new_caption and scale != 1 and any(it.money and it.kind == "num" for it in row.items):
                        for it in row.items:
                            if it.kind == "text":
                                it.text = INLINE_UNITS.sub(new_caption, it.text)
            elif b.kind == "heading" and b.units and new_caption:
                b.units = new_caption
            elif b.kind == "units" and new_caption:
                b.text = new_caption
        if sec.sign:
            for row in sec.sign.body:
                for it in row.items:
                    one(it)


def shown(it, scale=1, dec=None):
    """The value as printed, as a Decimal (for rounding-difference checks)."""
    if it.money and scale != 1:
        return quant(it.raw / scale, dec)
    return quant(it.raw, it.dec or 0)


# ------------------------------------------------------------------ pack assembly

PAIRS = [("notes1", ["Notes_1", "Notes-1"]), ("notes2", ["Notes_2", "Notes-2", "Notes2"]),
         ("notes3", ["Notes_3", "Notes-3"]), ("adisc", ["A_Disc", "A-Disc"])]
TITLE_DROP = re.compile(r"^(notes (forming part of|to) (the )?financial statements.*|\(cin\b.*|\(address\b.*|"
                        r"significant accounting policies and notes.*)$", re.I)


def visible_content_rows(sh):
    rows, _, _ = grid_rows(sh)
    return sum(1 for r in rows if r.items)


def choose_sheet(book, cands, master):
    """Which of a pair is the printable output: the one the utility leaves visible; if that does
    not decide it, the Master's vertical-format switch (Notes 2), then the fuller sheet."""
    have = [c for c in cands if c in book.sheets]
    if not have:
        return None, "none of %s present" % "/".join(cands)
    if len(have) == 1:
        return have[0], "only candidate present"
    vis = [c for c in have if book.sheets[c].state == "visible"]
    if "Notes2" in have and str(master.get("notes2_vertical", "No")).strip().lower() == "yes":
        return "Notes2", "Master 'Notes 2 (Vertical Format)' is Yes"
    if len(vis) == 1:
        return vis[0], "the only visible sheet of %s (others are hidden workings)" % "/".join(have)
    pool = [c for c in (vis or have) if c != "Notes2"] or have
    best = max(pool, key=lambda c: visible_content_rows(book.sheets[c]))
    return best, "most unhidden content among %s" % "/".join(pool)


class Pack:
    def __init__(self):
        self.sections = []; self.entity = ""; self.sublines = []; self.choices = []
        self.missing = []; self.fixes = []; self.master = {}; self.empty_heads = []; self.duplicates = []; self.cfs_nil = 0


def build_pack(book, master, keep_nil=False):
    pack = Pack(); pack.master = master
    plan = [("bs", "BS", True), ("pl", "P&L", True)]
    if str(master.get("cfs", "Yes")).strip().lower() != "no":
        plan.append(("cfs", "CFS", True))
    else:
        pack.missing.append("Cash flow statement: Master says 'Cash Flow Applicable' = No; not printed and not constructed.")
    if str(master.get("policies", "Yes")).strip().lower() != "no":
        plan.append(("policies", "Policies", False))
    for key, cands in PAIRS:
        name, why = choose_sheet(book, cands, master)
        pack.choices.append((key, name, why))
        if name:
            plan.append((key, name, False))
    for key, name, face in plan:
        sh = book.sheets.get(name)
        if sh is None:
            pack.missing.append(f"Sheet '{name}' not found in the workbook.")
            continue
        sec = extract(sh, key, name, faces=face)
        # the sheet's own title lines
        lead = []
        while sec.blocks and sec.blocks[0].kind in ("para", "units"):
            b = sec.blocks[0]
            if b.kind == "para" and not face and not (b.bold and len(lead) < 4) and not TITLE_DROP.match(b.text):
                break
            if b.kind == "para" and not face and lead and not TITLE_DROP.match(b.text) and b.text != pack.entity:
                break
            lead.append(sec.blocks.pop(0))
        sec.head_lines = [b.text for b in lead if b.kind == "para"]
        if face:        # the units line stays with the statement, directly above its table
            sec.blocks[0:0] = [b for b in lead if b.kind == "units"][:1]
            if not any(b.kind == "units" for b in sec.blocks) and sec.units:
                sec.blocks.insert(0, Block("units", text=sec.units, src=None))
        if face and not sec.blocks:
            pack.missing.append(f"{name}: no statement rows found.")
            continue
        if not face and not any(b.kind in ("table", "para", "heading") for b in sec.blocks):
            continue
        if key == "bs" and sec.head_lines:
            pack.entity = sec.head_lines[0]
        pack.sections.append(sec)
    # Master 'Face Printing' = 'Without Zero balance on Face': the utility applies it to BS and P&L by
    # hiding rows; older versions leave every template line of the cash flow visible. Same rule here.
    pack.cfs_nil = 0
    if "without zero" in str(master.get("face_print", "")).lower() and not keep_nil:
        for sec in pack.sections:
            if sec.key != "cfs":
                continue
            for b in sec.blocks:
                if b.kind != "table":
                    continue
                keep = []
                for row in b.table.body:
                    nums = [it for it in row.items if it.kind == "num"]
                    if row.kind == "line" and nums and all(it.raw == 0 for it in nums) and len(nums) == len(
                            [it for it in row.items if it.kind != "text"]):
                        pack.cfs_nil += 1
                        if row.gap and keep is not None:
                            pass
                        continue
                    keep.append(row)
                b.table.body = keep
    # the utility's own page-continuation rows ("Total continued" / "... from previous page") belong to
    # its Excel pagination; here the table simply runs on under a repeated header
    cont_a = re.compile(r"^\s*total continued\s*$", re.I)
    cont_b = re.compile(r"^\s*total continued from previous page\s*$", re.I)
    for sec in pack.sections:
        bl, i = sec.blocks, 0
        while i < len(bl):
            b = bl[i]
            if (b.kind == "table" and b.table.body and cont_a.match(b.table.body[-1].label()) and i + 2 < len(bl)
                    and bl[i + 1].kind == "heading" and not bl[i + 1].num and bl[i + 2].kind == "table"
                    and bl[i + 2].table.body and cont_b.match(bl[i + 2].table.body[0].label())
                    and bl[i + 2].table.starts == b.table.starts):
                r0 = b.table.body[-1].r
                b.table.body = b.table.body[:-1] + bl[i + 2].table.body[1:]
                pack.fixes.append(f"{sec.sheet}: the utility's page-continuation rows around row {r0} ('Total continued' / "
                                  f"'Total continued from previous page' and the repeated heading) are not printed")
                del bl[i + 1:i + 3]
                continue
            # the other wording: a line "Continued to next page" under the table, then the heading again
            if (b.kind == "table" and i + 3 < len(bl) and bl[i + 1].kind in ("para", "heading")
                    and re.match(r"^\s*continued (to|on) next page\s*$", bl[i + 1].text or "", re.I)
                    and bl[i + 2].kind == "heading" and not bl[i + 2].num and bl[i + 3].kind == "table"
                    and bl[i + 3].table.body and re.match(r"^\s*continued from previous page\s*$", bl[i + 3].table.body[0].label(), re.I)
                    and bl[i + 3].table.starts == b.table.starts):
                r0 = bl[i + 1].r
                b.table.body = b.table.body + bl[i + 3].table.body[1:]
                pack.fixes.append(f"{sec.sheet}: the utility's page-continuation rows around row {r0} ('Continued to next page' / "
                                  f"'Continued from previous page' and the repeated heading) are not printed")
                del bl[i + 1:i + 4]
                continue
            i += 1
    # the same schedule left visible twice (the utility keeps alternative layouts of the fixed asset note)
    pack.duplicates = []
    for sec in pack.sections:
        seen = {}
        for b in sec.blocks:
            if b.kind != "table":
                continue
            figs = tuple(round(it.raw, 2) for row in b.table.body for it in row.items
                         if it.kind == "num" and isinstance(it.raw, (int, float)) and it.raw)
            if len(figs) >= 6 and b.table.body:
                if figs in seen:
                    pack.duplicates.append(f"{sec.sheet}: rows {b.table.body[0].r}-{b.table.body[-1].r} repeat the figures of rows {seen[figs]}")
                else:
                    seen[figs] = f"{b.table.body[0].r}-{b.table.body[-1].r}"
    pack.empty_heads = []
    for sec in pack.sections:
        bl = sec.blocks
        for i, b in enumerate(bl):
            nxt = bl[i + 1] if i + 1 < len(bl) else None
            if b.kind == "heading" and (nxt is None or nxt.kind == "heading" or
                                        (nxt.kind == "table" and not nxt.table.body)):
                pack.empty_heads.append(f"{sec.sheet} row {b.r}: {(b.num + ' ') if b.num else ''}{b.text}")
    for sec in pack.sections:
        cleanup(sec, pack)
        if not keep_nil and sec.key not in ("bs", "pl", "cfs"):
            prune_nil_rows(sec)
    return pack


def prune_nil_rows(sec):
    """Schedules with five or more amount columns (fixed assets and the like): rows whose every
    amount is nil say nothing and the utility leaves dozens of them visible. They are not printed;
    the count goes in the validation summary. Captions left with nothing under them go too."""
    sec.pruned_nil = 0
    keep_blocks = []
    for b in sec.blocks:
        if b.kind != "table" or sum(1 for k in b.table.colkind if k == "num") < 5:
            keep_blocks.append(b)
            continue
        t = b.table
        body = []
        for row in t.body:
            nums = [it for it in row.items if it.kind != "text"]
            if len(nums) >= 5 and all(it.is_num and it.raw == 0 for it in nums):
                sec.pruned_nil += 1
                continue
            body.append(row)
        out = []
        for i, row in enumerate(body):
            if row.kind in ("caption", "plain"):
                nxt = body[i + 1] if i + 1 < len(body) else None
                if nxt is None or nxt.kind in ("caption", "plain"):
                    if any(r.kind not in ("caption", "plain") for r in t.body):
                        sec.pruned_nil += 1
                        continue
            out.append(row)
        if not out and t.body:
            continue                    # the whole schedule was nil
        t.body = out
        keep_blocks.append(b)
    sec.blocks = keep_blocks


def cleanup(sec, pack):
    """Narrow, reported repairs of text the utility itself garbles."""
    def fix(text, where):
        t = re.sub(r"\b(ended(?: on)?)\s+As at\s+", r"\1 ", text)
        t = t.replace("\n", " ") if where == "title" else t
        t2 = re.sub(r"(Date:)\s*0?0-(January|Jan)-(1900|00)\b", r"\1", t)
        if t2 != t:
            pack.fixes.append(f"{sec.sheet}: sign date is blank in Master; the utility prints '{t.strip()}', printed here as 'Date:'")
        elif t != text and where != "title":
            pack.fixes.append(f"{sec.sheet}: '{clean(text)}' printed as '{clean(t)}'")
        elif where == "title" and re.search(r"ended(?: on)?\s+As at", text):
            pack.fixes.append(f"{sec.sheet}: title '{clean(text)}' printed as '{clean(t)}' (the utility repeats its date prefix)")
        return t2
    sec.head_lines = [fix(t, "title") for t in sec.head_lines]
    if sec.sign:
        for row in sec.sign.body:
            for it in row.items:
                if it.kind == "text":
                    it.text = fix(it.text, "sign")
    # A sub-heading that links to an empty cell comes through as a lone 0 in the caption column
    # (the utility's fixed asset schedule does this for an unused class heading). Not an amount.
    for b in sec.blocks:
        if b.kind != "table":
            continue
        keep = []
        for row in b.table.body:
            it = row.items[0] if len(row.items) == 1 else None
            if it is not None and it.ci == 0 and it.kind != "text" and it.raw == 0 and \
                    re.fullmatch(r"=?[A-Za-z_0-9'\-]+![$A-Z0-9]+", it.formula or ""):
                pack.fixes.append(f"{it.src}: a caption linked to an empty cell shows 0 in the utility; the row is left out")
                continue
            keep.append(row)
        b.table.body = keep
