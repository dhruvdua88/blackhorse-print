"""Layout (shared by HTML and Word) and the HTML/CSS + WeasyPrint side of the pack."""
import base64
import html
import io
import re
from pathlib import Path

from bh_model import Table, Row, TOTAL_RE

HERE = Path(__file__).resolve().parent
FONT_DIR = HERE / "fonts"
FONT_NAME = "Carlito"            # metric-compatible with Calibri; tabular lining figures; has the rupee sign
FONT_FILES = {("normal", "normal"): "Carlito-Regular.ttf", ("bold", "normal"): "Carlito-Bold.ttf",
              ("normal", "italic"): "Carlito-Italic.ttf", ("bold", "italic"): "Carlito-BoldItalic.ttf"}

PAGE_W, PAGE_H = 210.0, 297.0
MARGIN = dict(top=14.0, right=14.0, bottom=16.0, left=14.0)
CONTENT_W = PAGE_W - MARGIN["left"] - MARGIN["right"]
FACE_NUM_MM = 25.0               # least width of an amount column on the statements
NOTE_NUM_MM = None               # same for the notes; None = by number of columns (num_floor)
_DEFAULTS = (dict(MARGIN), FACE_NUM_MM, NOTE_NUM_MM)


def set_layout(margins=None, face_num=None, note_num=None):
    """Pack-level layout choices from the print settings file; called once per run. No argument = defaults."""
    global CONTENT_W, FACE_NUM_MM, NOTE_NUM_MM
    MARGIN.update(_DEFAULTS[0]); MARGIN.update(margins or {})
    CONTENT_W = PAGE_W - MARGIN["left"] - MARGIN["right"]
    FACE_NUM_MM = face_num or _DEFAULTS[1]; NOTE_NUM_MM = note_num or _DEFAULTS[2]
NOTE_GUTTER = 9.0                # hanging column for note numbers
NOTES_PT = 9.5
FLOOR_PT = 9.0

# density ladder for the one-page statements: (font pt, cell padding mm, section gap mm, signing gap mm, line height)
PRESETS = [(10.5, 0.95, 2.4, 14, 1.28), (10.5, 0.70, 1.8, 13, 1.26), (10.0, 0.80, 2.0, 13, 1.26),
           (10.0, 0.60, 1.5, 12, 1.24), (10.0, 0.42, 1.0, 11, 1.21), (9.5, 0.55, 1.2, 11, 1.22), (9.5, 0.40, 0.9, 10, 1.20), (9.0, 0.40, 0.8, 10, 1.20),
           (9.0, 0.25, 0.5, 9, 1.17), (9.0, 0.12, 0.3, 8, 1.14), (9.0, 0.05, 0.0, 7, 1.10)]

_metrics = {}


def _font(bold):
    if bold not in _metrics:
        from fontTools.ttLib import TTFont
        import logging
        logging.getLogger("fontTools").setLevel(logging.ERROR)
        f = TTFont(FONT_DIR / FONT_FILES[("bold" if bold else "normal", "normal")])
        _metrics[bold] = (f.getBestCmap(), f["hmtx"], f["head"].unitsPerEm)
    return _metrics[bold]


def text_mm(s, pt, bold=False):
    """Width of a string in mm, from the bundled font's own advance widths."""
    cmap, hmtx, upm = _font(bold)
    w = 0
    for ch in s:
        g = cmap.get(ord(ch))
        w += hmtx[g][0] if g else upm * 0.55
    return w / upm * pt * 0.3528


def word_mm(s, pt, bold=False):
    return max((text_mm(w, pt, bold) for w in s.replace("\n", " ").replace("/", "/ ").split()), default=0)


# ------------------------------------------------------------------ table layout

PAD_MM = 3.6     # left+right cell padding (2.6) plus air between figure columns


def measure(t, pt):
    """Per column: (minimum width mm, is fixed-width figure column)."""
    n = len(t.starts)
    need = [0.0] * n
    for row in t.body:
        for it in row.items:
            if it.span == 1:
                bold = it.bold or row.kind == "total"
                if t.colkind[it.ci] == "num" and it.kind != "text":
                    need[it.ci] = max(need[it.ci], text_mm(it.text, pt, bold))
                elif t.colkind[it.ci] == "num":          # words in a figure column ("60 years", "100% of IALM 2012-14")
                    need[it.ci] = max(need[it.ci], min(text_mm(it.text, pt, bold), 42), word_mm(it.text, pt, bold))
                elif t.colkind[it.ci] == "text":      # short text columns (Relationship, Currency) should not wrap
                    need[it.ci] = max(need[it.ci], min(text_mm(it.text, pt, bold), 42), min(word_mm(it.text, pt, bold), 60))
                else:
                    need[it.ci] = max(need[it.ci], min(word_mm(it.text, pt, bold), 60))
    for row in t.head:
        for it in row.items:
            if it.span == 1:
                need[it.ci] = max(need[it.ci], word_mm(it.text, pt, True))
                ws = it.text.split()
                # an ageing bucket with no amounts in it is not typed as a figure column, hence the digit test
                if (t.colkind[it.ci] == "num" or (t.colkind[it.ci] != "label" and re.search(r"\d", it.text))) \
                        and "\n" not in it.text and 2 <= len(ws) <= 5:
                    # a short heading over a figure column takes two lines at most ("6 months- / 1 year")
                    need[it.ci] = max(need[it.ci], min(max(text_mm(" ".join(ws[:k]), pt, True), text_mm(" ".join(ws[k:]), pt, True))
                                                       for k in range(1, len(ws))))
                if t.colkind[it.ci] == "num":      # short header lines such as a date stay on one line
                    need[it.ci] = max([need[it.ci]] + [text_mm(ln, pt, True) for ln in it.text.split("\n") if len(ln) <= 16 and re.search(r"\d{4}", ln)])
    return [w + PAD_MM for w in need]


def num_floor(k):
    """Least width (mm) of a figure column: roomy for the usual two, tighter as columns multiply."""
    return 22.0 if k <= 4 else (15.0 if k <= 7 else 12.5)


def widths_for(t, avail, pt):
    """Column widths in mm filling `avail`, or None if the table cannot fit at this size."""
    n = len(t.starts)
    if n == 0:
        return []
    need = measure(t, pt)
    fixed = [j for j in range(n) if t.colkind[j] in ("num", "note")]
    flex = [j for j in range(n) if j not in fixed]
    w = [0.0] * n
    floor = FACE_NUM_MM if t.face else (NOTE_NUM_MM or num_floor(len(fixed)))
    for j in fixed:
        w[j] = max(need[j], 11.0) if t.colkind[j] == "note" else max(need[j], floor)
    if not flex:
        tot = sum(w)
        if tot > avail:
            return None
        return [x * avail / tot for x in w]
    mins = {j: max(need[j], 34.0 if t.colkind[j] == "label" else 14.0) for j in flex}
    rest = avail - sum(w)
    if rest < sum(mins.values()):
        return None
    weights = {j: max(t.src_w[j], 1.0) * (1.6 if t.colkind[j] == "label" else 1.0) for j in flex}
    # hand out the remaining width by source proportion, never below a column's minimum
    pending = set(flex)
    while pending:
        tw = sum(weights[j] for j in pending)
        short = [j for j in pending if rest * weights[j] / tw < mins[j]]
        if not short:
            for j in pending:
                w[j] = rest * weights[j] / tw
            break
        for j in short:
            w[j] = mins[j]; rest -= mins[j]; pending.discard(j)
    return w


def split_table(t, avail, pt):
    """A table too wide for the page becomes stacked parts that each repeat the caption column.
    Cuts fall between top-level header groups (Gross Block | Depreciation | Net Block)."""
    n = len(t.starts)
    need = measure(t, pt)
    lead = 1 if t.colkind and t.colkind[0] == "label" else 0
    groups = []
    if t.head:
        covered = set()
        for it in sorted(t.head[0].items, key=lambda x: x.ci):
            cols = [j for j in range(it.ci, it.ci + it.span) if j >= lead]
            if cols:
                groups.append(cols); covered.update(cols)
        for j in range(lead, n):
            if j not in covered:
                groups.append([j])
        groups.sort(key=lambda g: g[0])
    else:
        groups = [[j] for j in range(lead, n)]
    lead_w = max(need[0], 34.0) if lead else 0
    fl = num_floor(sum(1 for k in t.colkind if k == "num"))
    gw = lambda g: sum(max(need[j], fl) for j in g)
    chunks, cur = [], []
    for g in groups:
        if gw(g) + lead_w > avail and len(g) > 1:          # a single group wider than the page: cut by column
            if cur:
                chunks.append(cur); cur = []
            for j in g:
                if cur and gw(cur + [j]) + lead_w > avail:
                    chunks.append(cur); cur = []
                cur = cur + [j]
            continue
        if cur and gw(cur + g) + lead_w > avail:
            chunks.append(cur); cur = []
        cur = cur + g
    if cur:
        chunks.append(cur)
    # same number of parts, but evenly filled: a greedy cut can leave one lonely column in the last part
    k = len(chunks)
    if k > 1 and all(gw(g) + lead_w <= avail for g in groups):
        target = sum(gw(g) for g in groups) / k
        even, cur, cw = [], [], 0.0
        for g in groups:
            w = gw(g)
            if cur and (cw + w + lead_w > avail or (cw + w / 2 > target and len(even) < k - 1)):
                even.append(cur); cur, cw = [], 0.0
            cur = cur + g; cw += w
        if cur:
            even.append(cur)
        if len(even) == k:
            chunks = even
    if len(chunks) <= 1:
        return [t]
    parts = []
    for k, cols in enumerate(chunks):
        keep = ([0] if lead else []) + cols
        remap = {j: i for i, j in enumerate(keep)}
        p = Table(); p.face = t.face; p.wide_part = (k + 1, len(chunks))
        p.starts = [t.starts[j] for j in keep]; p.colkind = [t.colkind[j] for j in keep]
        p.src_w = [t.src_w[j] for j in keep]

        def cut(row):
            items = []
            for it in row.items:
                js = [j for j in range(it.ci, it.ci + it.span) if j in remap]
                if not js:
                    continue
                c = _copy(it); c.ci = remap[js[0]]; c.span = len(js)
                if len(row.items) == 1 and it.ci == 0 and it.span >= n:
                    c.span = len(keep)
                items.append(c)
            r = Row(row.r, items); r.kind = row.kind; r.gap = row.gap; r.cont = getattr(row, "cont", False)
            r.brk = getattr(row, "brk", False)
            return r
        p.head = [cut(r) for r in t.head]
        p.body = [r for r in (cut(r) for r in t.body) if r.items]
        parts.append(p)
    return parts


def _copy(it):
    c = it.__class__()
    for s in it.__slots__:
        if hasattr(it, s):
            setattr(c, s, getattr(it, s))
    return c


def layout(t, avail, pt_options):
    """-> (pt, [(table part, [widths mm])]). Tries the given sizes whole, then splits at the smallest."""
    for pt in pt_options:
        w = widths_for(t, avail, pt)
        if w is not None:
            return pt, [(t, w)]
    pt = pt_options[-1]
    out = []
    for p in split_table(t, avail, pt):
        w = widths_for(p, avail, pt)
        if w is None:
            # ponytail: last resort, equal figure columns; a column this narrow can wrap a figure.
            # Reaching here means more columns than an A4 portrait page holds at 9 pt even after splitting.
            need = measure(p, pt); tot = sum(need)
            w = [x * avail / tot for x in need]
            p.overfull = True
        out.append((p, w))
    return pt, out


def sign_widths(t, avail, pt):
    """Signature block columns: the utility's proportions, widened where a name would otherwise wrap."""
    tot = sum(t.src_w) or 1
    w = [x / tot * avail for x in t.src_w]
    need = [0.0] * len(w)
    for row in t.body:
        for it in row.items:
            if it.span == 1 and it.kind == "text":
                need[it.ci] = max(need[it.ci], min(text_mm(it.text, pt, it.bold) + 3.0, avail * 0.5))
    want = [max(a, b) for a, b in zip(w, need)]
    over = sum(want) - avail
    if over > 0:
        slack = [max(0.0, a - b) for a, b in zip(want, need)]
        ts = sum(slack)
        want = [a - (sl / ts * over if ts else 0) for a, sl in zip(want, slack)] if ts >= over else [x * avail / sum(want) for x in want]
    return want


def row_cells(row, n):
    """Cells of a row left to right with empty fillers: [(item or None, colspan)]."""
    out, j = [], 0
    for it in sorted(row.items, key=lambda x: x.ci):
        if it.ci < j:
            continue
        if it.ci > j:
            out.append((None, it.ci - j))
        out.append((it, min(it.span, n - it.ci)))
        j = it.ci + min(it.span, n - it.ci)
    if j < n:
        out.append((None, n - j))
    return out


def head_matrix(t):
    """Header rows with row-spans resolved: list of rows of (item|None, colspan, rowspan)."""
    n = len(t.starts)
    busy = [0] * n
    rows = []
    for hi, row in enumerate(t.head):
        cells, j = [], 0
        items = {it.ci: it for it in row.items}
        while j < n:
            if busy[j] > 0:
                busy[j] -= 1; j += 1
                continue
            it = items.get(j)
            if it is None:
                k = j
                while k < n and busy[k] == 0 and k not in items:
                    k += 1
                cells.append((None, k - j, 1)); j = k
                continue
            span = min(it.span, n - j)
            rs = min(it.rowspan, len(t.head) - hi)
            for k in range(j, j + span):
                busy[k] = rs - 1
            cells.append((it, span, rs)); j += span
        rows.append(cells)
    return rows


# ------------------------------------------------------------------ HTML

def esc(s):
    return html.escape(str(s), quote=False).replace("\n", "<br>")


def font_face_css(used_chars):
    """Embed a subset of the bundled font so the HTML is self-contained."""
    from fontTools import subset
    import logging
    logging.getLogger("fontTools").setLevel(logging.ERROR)
    codes = set(range(0x20, 0x250)) | set(range(0x2000, 0x2070)) | set(range(0x20A0, 0x20C0)) | {ord(c) for c in used_chars}
    css = []
    for (weight, style), fn in FONT_FILES.items():
        opts = subset.Options(); opts.layout_features = ["*"]; opts.notdef_outline = True; opts.name_IDs = ["*"]
        font = subset.load_font(str(FONT_DIR / fn), opts)
        s = subset.Subsetter(opts); s.populate(unicodes=codes); s.subset(font)
        buf = io.BytesIO(); font.save(buf)
        b64 = base64.b64encode(buf.getvalue()).decode()
        css.append(f"@font-face{{font-family:'{FONT_NAME}';font-weight:{weight};font-style:{style};"
                   f"src:url(data:font/ttf;base64,{b64}) format('truetype');}}")
    return "\n".join(css)


CSS = """
@page { size: 210mm 297mm; margin: %(mt)smm %(mr)smm %(mb)smm %(ml)smm;
  @bottom-left { content: "%(entity)s"; font: 7.5pt '%(font)s'; color: #444; vertical-align: top; padding-top: 3mm; }
  @bottom-right { content: "Page " counter(page) " of " counter(pages); font: 7.5pt '%(font)s'; color: #444; vertical-align: top; padding-top: 3mm; }
  %(draft_box)s
}
@page notes { margin-top: 24mm;
  @top-left { content: element(nhead); width: 100%%; vertical-align: bottom; padding-bottom: 2.5mm; } }
html { font-family: '%(font)s', Calibri, Arial, sans-serif; font-size: %(npt)spt; color: #000; background: #fff;
  font-variant-numeric: tabular-nums lining-nums; line-height: 1.25; }
body { margin: 0; }
* { box-sizing: border-box; }
table { border-collapse: collapse; width: 100%%; table-layout: fixed; }
td, th { padding: var(--pad, .5mm) 1.3mm; vertical-align: bottom; overflow-wrap: break-word; text-align: left; font-weight: normal; }
td.n { text-align: right; white-space: nowrap; }
th.n, td.r { text-align: right; }
td.c, th.c { text-align: center; }
th { font-weight: bold; vertical-align: bottom; }
thead th { border-top: .6pt solid #000; border-bottom: .6pt solid #000; padding-top: .7mm; padding-bottom: .7mm; }
thead tr + tr th { border-top: none; }
thead th.grp { border-bottom: .4pt solid #000; text-align: center; }
tr { break-inside: avoid; }
tr.total td { font-weight: bold; }
tr.total td.n { border-top: .5pt solid #000; }
tr.grand td.n { border-top: .5pt solid #000; border-bottom: 1.6pt double #000; }
tr.total, tr.grand, tr.cont { break-before: avoid; }
tr.caption td { font-weight: bold; break-after: avoid; }
tr.caption, tr.plain { break-after: avoid; }
tbody tr:last-child td { border-bottom: .6pt solid #000; }
tr.grand:last-child td.n { border-bottom: 1.6pt double #000; }
.b { font-weight: bold; } .i { font-style: italic; }

/* primary statements: one page each */
section.face { break-before: page; break-after: page; font-size: var(--fs); line-height: var(--lh); }
section.face:first-of-type { break-before: auto; }
.face header { margin-bottom: 1.5mm; }
.face .ent { font-size: 1.22em; font-weight: bold; }
.face .sub { font-size: .86em; color: #222; }
.face .ttl { font-size: 1.08em; font-weight: bold; margin-top: .8mm; }
.units { text-align: right; font-size: .9em; font-style: italic; margin: 0 0 .6mm; }
.face tr.gap td { padding-top: calc(var(--pad) + var(--gap)); }
.face p { margin: 1mm 0; text-align: justify; }
.face table + table { margin-top: 1.5mm; }
.face tr.foot td { padding-top: 1.6mm; border-bottom: none; font-size: .95em; }
.face tbody tr.lastline td { border-bottom: .6pt solid #000; }
.face tbody tr:last-child td { border-bottom: none; }

/* signature block */
table.sign { margin-top: 3mm; break-inside: avoid; width: 100%%; }
table.sign td { padding: .15mm 1.3mm .15mm 0; border: none !important; vertical-align: top; }
table.sign td.n { padding-right: 0; white-space: normal; }
table.sign tr.space td { height: var(--signgap, 12mm); }

/* notes */
section.notes { page: notes; break-before: page; padding-left: %(gutter)smm; font-size: %(npt)spt; --pad: .45mm; }
.nhead { position: running(nhead); border-bottom: .6pt solid #000; padding-bottom: 1mm; }
.nhead .ent { font-weight: bold; font-size: 11pt; }
.nhead .ttl { font-size: 9.5pt; }
h3, h4 { font-size: 1em; margin: 3.2mm 0 1mm; display: flex; break-after: avoid; break-inside: avoid; }
h3 .num, h4 .num, .mp .mk { flex: 0 0 %(gutter)smm; margin-left: -%(gutter)smm; }
h3 .t, h4 .t { flex: 1; }
h3 .u, h4 .u { font-weight: normal; font-style: italic; font-size: .9em; white-space: nowrap; padding-left: 4mm; align-self: flex-end; }
h3.pol { margin-top: 3.6mm; }
p.para { margin: .8mm 0 1.2mm; text-align: justify; orphans: 2; widows: 2; }
p.para.b { break-after: avoid; text-align: left; margin-top: 2mm; }
.mp { display: flex; margin: .8mm 0 1.2mm; } .mp p { margin: 0; flex: 1; text-align: justify; }
.keep { break-inside: avoid; }
section.notes table.grid { margin: .6mm 0 1.6mm; }
.partnote { font-size: .85em; font-style: italic; margin: 0 0 .3mm; break-after: avoid; }
.secbreak { height: 2mm; }
.pb { break-before: page; height: 0; }
tr.pb { break-before: page; }
.draftmark { position: fixed; top: 105mm; left: 0; width: 100%%; text-align: center; font-size: 110pt; font-weight: bold;
  color: rgba(0,0,0,.07); transform: rotate(-35deg); z-index: -1; letter-spacing: 8pt; }
@media screen { body { max-width: 182mm; margin: 10mm auto; } section.face { margin-bottom: 14mm; } .draftmark { display: none; }
  .nhead { border-bottom: .6pt solid #000; margin-bottom: 2mm; } }
"""


class Html:
    def __init__(self, pack, presets, draft=False):
        self.pack = pack; self.presets = presets; self.draft = draft
        self.split_notes = []      # tables that had to be split to stay portrait
        self.overfull = []

    # ---- pieces
    def td(self, it, span, kind, tag="td", extra="", rowspan=1):
        cls = []
        if it is None:
            return f"<{tag}{' colspan=%d' % span if span > 1 else ''}></{tag}>"
        if kind == "note":
            cls.append("c")
        elif kind == "label":
            pass
        elif it.kind != "text" and kind == "num":
            cls.append("n")
        elif kind == "num":
            cls.append("r")                 # text in a figure column: right-aligned but free to wrap
        elif it.kind != "text":
            cls.append("n" if kind == "num" else "c")
        elif kind != "label" and it.align == "center":
            cls.append("c")
        elif kind != "label" and it.align == "right":
            cls.append("r")
        if it.bold and tag == "td":
            cls.append("b")
        if it.italic:
            cls.append("i")
        if extra:
            cls.append(extra)
        style = f' style="padding-left:{1.3 + min(it.indent, 14) * 0.55:.2f}mm"' if it.kind == "text" and it.indent and kind == "label" else ""
        a = (f' class="{" ".join(cls)}"' if cls else "") + (f" colspan={span}" if span > 1 else "") + \
            (f" rowspan={rowspan}" if rowspan > 1 else "") + style
        return f"<{tag}{a}>{esc(it.text)}</{tag}>"

    def table(self, t, widths, cls="grid"):
        n = len(t.starts)
        tot = sum(widths) or 1
        o = [f'<table class="{cls}">', "<colgroup>" + "".join(f'<col style="width:{w / tot * 100:.3f}%">' for w in widths) + "</colgroup>"]
        if t.head:
            o.append("<thead>")
            for cells in head_matrix(t):
                o.append("<tr>")
                for it, span, rs in cells:
                    if it is None:
                        o.append(f"<th{' colspan=%d' % span if span > 1 else ''}></th>")
                        continue
                    kind = t.colkind[it.ci]
                    c = "grp c" if span > 1 else ("n" if kind == "num" else ("c" if kind == "note" or (kind == "text" and it.align == "center") else ""))
                    a = (f' class="{c}"' if c else "") + (f" colspan={span}" if span > 1 else "") + (f" rowspan={rs}" if rs > 1 else "")
                    o.append(f'<th scope="col"{a}>{esc(it.text)}</th>')
                o.append("</tr>")
            o.append("</thead>")
        o.append("<tbody>")
        last_line = max((i for i, r in enumerate(t.body) if r.kind != "foot"), default=-1)
        for i, row in enumerate(t.body):
            lab = row.label()
            rc = {"total": "total", "caption": "caption", "plain": "plain", "foot": "foot"}.get(row.kind, "")
            if row.kind == "total" and t.face and GRAND.match(lab):
                rc = "grand"
            if row.gap and i:
                rc += " gap"
            if getattr(row, "cont", False):
                rc += " cont"
            if t.face and i == last_line:
                rc += " lastline"
            if getattr(row, "brk", False) and not t.face and i:
                rc += " pb"
            o.append(f'<tr class="{rc.strip()}">' if rc.strip() else "<tr>")
            for it, span in row_cells(row, n):
                kind = t.colkind[it.ci] if it is not None else ""
                if it is not None and span > 1:
                    kind = "label" if it.ci == 0 else ("note" if kind == "note" else "text")
                o.append(self.td(it, span, kind))
            o.append("</tr>")
        o.append("</tbody></table>")
        return "".join(o)

    def sign(self, t, avail=None, pt=NOTES_PT):
        avail = avail or CONTENT_W
        if t is None or not t.body:
            return ""
        n = len(t.starts)
        ws = sign_widths(t, avail, pt)
        tot = sum(ws) or 1
        o = ['<table class="sign"><colgroup>' + "".join(f'<col style="width:{w / tot * 100:.2f}%">' for w in ws) + "</colgroup>"]
        for row in t.body:
            if not row.items:
                o.append(f'<tr class="space"><td colspan={n}></td></tr>')
                continue
            o.append("<tr>")
            for it, span in row_cells(row, n):
                if it is None:
                    o.append(f"<td{' colspan=%d' % span if span > 1 else ''}></td>")
                else:
                    cls = " ".join(c for c in ("b" if it.bold else "", "n" if it.align == "right" else "") if c)
                    o.append(f"<td{' class=%r' % cls if cls else ''}{' colspan=%d' % span if span > 1 else ''}>{esc(it.text)}</td>")
            o.append("</tr>")
        o.append("</table>")
        return "".join(o)

    def face(self, sec, preset):
        pt, pad, gap, sgap, lh = preset
        o = [f'<section class="face" id="{sec.key}" style="--fs:{pt}pt;--pad:{pad}mm;--gap:{gap}mm;--signgap:{sgap}mm;--lh:{lh}">', "<header>"]
        for i, line in enumerate(sec.head_lines):
            c = "ent" if i == 0 else ("ttl" if i == len(sec.head_lines) - 1 else "sub")
            o.append(f'<div class="{c}">{esc(line)}</div>')
        o.append("</header>")
        for b in sec.blocks:
            if b.kind == "units":
                o.append(f'<div class="units">{esc(b.text)}</div>')
            elif b.kind == "table":
                t = b.table
                for row in t.body:
                    if row.kind == "textrow" and SEE.match(row.label()):
                        row.kind = "foot"
                w = widths_for(t, CONTENT_W, pt)
                if w is None:
                    w = [CONTENT_W / len(t.starts)] * len(t.starts)
                    self.overfull.append(f"{sec.sheet}: statement table has more columns than fit at {pt} pt")
                o.append(self.table(t, w, "ft"))
            elif b.kind == "para":
                o.append(f'<p class="{"b" if b.bold else ""}">{esc(b.text)}</p>')
            elif b.kind == "heading":
                o.append(f'<p class="b">{esc(((b.num + " ") if b.num else "") + b.text)}</p>')
        o.append(self.sign(sec.sign, CONTENT_W, pt))
        o.append(f'<a id="{sec.key}-end"></a></section>')
        return "".join(o)

    def notes(self, sections):
        ent = esc(self.pack.entity)
        title = "Notes forming part of the Financial Statements"
        o = ['<section class="notes" id="notes">',
             f'<div class="nhead"><div class="ent">{ent}</div><div class="ttl">{title}</div></div>',
             f'<div class="nhead"><div class="ent">{ent}</div><div class="ttl">{title} (continued)</div></div>']
        avail = CONTENT_W - NOTE_GUTTER
        for si, sec in enumerate(sections):
            if si:
                o.append('<div class="secbreak"></div>')
            o.append(f'<a id="sec-{sec.key}"></a>')
            blocks = sec.blocks
            i = 0
            while i < len(blocks):
                b = blocks[i]
                if getattr(b, "brk", False):
                    o.append('<div class="pb"></div>')
                if b.kind in ("heading",) or (b.kind == "para" and b.bold and not b.wide):
                    # keep a heading with the block it introduces when that block is short
                    nxt = blocks[i + 1] if i + 1 < len(blocks) else None
                    # (a table printed in stacked parts is not held together: only its heading stays with it)
                    small = nxt is not None and ((nxt.kind == "table" and len(nxt.table.body) <= 12
                                                  and len(layout(nxt.table, avail, [NOTES_PT, FLOOR_PT])[1]) == 1) or
                                                 (nxt.kind == "para" and len(nxt.text) < 900))
                    if small and nxt.kind != "heading":
                        o.append('<div class="keep">' + self.block(b, sec, avail) + self.block(nxt, sec, avail) + "</div>")
                        i += 2
                        continue
                o.append(self.block(b, sec, avail))
                i += 1
            if sec.sign:
                o.append(self.sign(sec.sign, avail, NOTES_PT))
        o.append('<a id="notes-end"></a></section>')
        return "".join(o)

    def block(self, b, sec, avail):
        if b.kind == "heading":
            tag = "h3" if b.level == 1 else "h4"
            num = f'<span class="num">{esc(b.num)}</span>' if b.num else '<span class="num"></span>'
            u = f'<span class="u">{esc(b.units)}</span>' if b.units else ""
            return f'<{tag}>{num}<span class="t">{esc(b.text)}</span>{u}</{tag}>'
        if b.kind == "para":
            cls = "para" + (" b" if b.bold else "") + (" i" if b.italic else "")
            if b.marker:
                return f'<div class="mp"><span class="mk">{esc(b.marker)}</span><p class="{cls[5:].strip()}">{esc(b.text)}</p></div>'
            return f'<p class="{cls}">{esc(b.text)}</p>'
        if b.kind == "units":
            return f'<div class="units">{esc(b.text)}</div>'
        if b.kind == "table":
            pt, parts = layout(b.table, avail, [NOTES_PT, FLOOR_PT])
            out = []
            if len(parts) > 1:
                self.split_notes.append(f"{sec.sheet} rows {b.table.body[0].r if b.table.body else '?'}+: {len(b.table.starts)} columns printed as {len(parts)} stacked parts to stay portrait at {pt} pt")
            for p, w in parts:
                if getattr(p, "overfull", False):
                    self.overfull.append(f"{sec.sheet}: a table part still exceeds the page width at {pt} pt")
                if p.wide_part:
                    out.append(f'<div class="partnote">Part {p.wide_part[0]} of {p.wide_part[1]}</div>')
                style = f' style="font-size:{pt}pt"' if pt != NOTES_PT else ""
                out.append(self.table(p, w).replace('<table class="grid">', f'<table class="grid"{style}>', 1))
            return "".join(out)
        return ""

    def document(self, only=None):
        pack = self.pack
        faces = [s for s in pack.sections if s.key in ("bs", "pl", "cfs")]
        notes = [s for s in pack.sections if s.key not in ("bs", "pl", "cfs")]
        body = []
        if self.draft:
            body.append('<div class="draftmark">DRAFT</div>')
        for s in faces:
            if only and s.key != only:
                continue
            body.append(self.face(s, self.presets.get(s.key, PRESETS[0])))
        if notes and not only:
            body.append(self.notes(notes))
        body = "".join(body)
        css = CSS % dict(mt=MARGIN["top"], mr=MARGIN["right"], mb=MARGIN["bottom"], ml=MARGIN["left"],
                         entity=pack.entity.replace('"', "'"), font=FONT_NAME, npt=NOTES_PT, gutter=NOTE_GUTTER,
                         draft_box=('@bottom-center { content: "DRAFT — subject to unresolved checks; not for signature"; '
                                    "font: bold 8.5pt '%s'; color: #000; vertical-align: top; padding-top: 2.6mm; }" % FONT_NAME) if self.draft else "")
        title = esc(f"{pack.entity} — Financial Statements")
        return (f'<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><title>{title}</title>'
                f"<style>{font_face_css(body)}\n{css}</style></head><body>{body}</body></html>")


import re
GRAND = re.compile(r"^\s*total\s+(assets|equity and liabilities|liabilities)", re.I)
SEE = re.compile(r"^\s*(see|the) accompanying notes", re.I)


WARNINGS = []      # WeasyPrint warnings from the most recent render


def render(html_text):
    from weasyprint import HTML
    import logging

    class Keep(logging.Handler):
        def emit(self, record):
            WARNINGS.append(record.getMessage())
    del WARNINGS[:]
    log = logging.getLogger("weasyprint")
    if not any(isinstance(h, Keep) for h in log.handlers):
        log.handlers = [Keep(level=logging.WARNING)]
        log.propagate = False
    log.setLevel(logging.WARNING)
    logging.getLogger("fontTools").setLevel(logging.ERROR)
    return HTML(string=html_text, base_url=str(HERE)).render()


def page_of(doc, anchor):
    for i, page in enumerate(doc.pages, 1):
        if anchor in page.anchors:
            return i
    return None


class FitError(Exception):
    pass


def fit_faces(pack, draft=False, start=0):
    """Step each primary statement down the density ladder (from step `start`) until it sits on exactly one page."""
    chosen = {}
    for sec in pack.sections:
        if sec.key not in ("bs", "pl", "cfs"):
            continue
        for preset in PRESETS[start:]:
            h = Html(pack, {sec.key: preset}, draft)
            doc = render(h.document(only=sec.key))
            if len(doc.pages) == 1 and not h.overfull:
                chosen[sec.key] = preset
                break
        else:
            rows = sum(len(b.table.body) for b in sec.blocks if b.kind == "table")
            raise FitError(
                f"{ {'bs': 'The balance sheet', 'pl': 'The statement of profit and loss', 'cfs': 'The cash flow statement'}[sec.key]} "
                f"(sheet {sec.sheet}) cannot fit legibly on one A4 portrait page: {rows} statement rows plus heading "
                f"and signature block still run to {len(doc.pages)} pages at the {FLOOR_PT:g} pt floor with the tightest "
                f"spacing. A decision is needed: shorten the statement in the utility (hide nil lines, shorten the "
                f"address line) or accept a smaller type size. Nothing was omitted or shrunk to force a fit.")
    return chosen
