"""Excel statements workbook: the whole print pack as printable worksheets, figures linked by formulas.

Same model, same column layout and same order as the PDF: BS, P&L, CFS (one page each), then one
Notes sheet (policies, every note and schedule, signature blocks), then a Checks sheet with the
tie-outs as live formulas. Note totals are sums of their own lines where the utility adds them
that way and statement figures point at the note figure they agree with.

Layout: every sheet is a grid of narrow equal columns; a table column is a merged run of them, so
tables of different shapes share one sheet and still print at the PDF's widths. Row heights are set
(Excel does not auto-fit merged cells), page breaks in the notes are placed here and a table that
runs over a page gets its header again after the break.

After writing, the file is recalculated through LibreOffice and read back (no formula error, every
figure equals the printed one, every line of the model is present) and converted to PDF (statements
one page each, every figure legible in the print)."""
import re
import shutil
import subprocess
import tempfile
from collections import Counter
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.pagebreak import Break
from openpyxl.worksheet.properties import PageSetupProperties

import bh_read
import bh_render as R
from bh_model import parse_sum, quant, shown, fmt_amount
from bh_render import NOTE_GUTTER, NOTES_PT, FLOOR_PT, GRAND, SEE, layout, widths_for, row_cells, head_matrix, text_mm

SHEET = {"bs": "BS", "pl": "P&L", "cfs": "CFS"}
NAMES = {"bs": "Balance Sheet", "pl": "Statement of Profit and Loss", "cfs": "Cash Flow Statement"}
FONT = "Calibri"                 # metric twin of the PDF's Carlito
G_PX = 4                         # grid column, whole pixels so that Excel does not round it
G_MM = G_PX * 25.4 / 96
MM = 72 / 25.4                   # points per mm
NOTES_TITLE = "Notes forming part of the Financial Statements"
DRAFT_LINE = "DRAFT — subject to unresolved checks; not for signature"
NOTICE = [
    "This workbook reproduces the print pack for review and printing.",
    "Sheets BS, P&L, CFS and Notes hold the same lines and figures as the PDF, in the same order, set up for A4 portrait: each statement "
    "prints on one page and the notes print one page wide with their page breaks already placed. To print the set, select those sheets "
    "(or choose Print Entire Workbook; this sheet and Checks then print as well).",
    "Figures are changed only in the utility workbook. Run the print tool again to refresh this file; edits made here are not read by anything.",
    "The signed version is the PDF.",
    "Statement lines point at their notes, note totals add their lines, and the Checks sheet holds the tie-outs as formulas. "
    "Amounts keep their full precision and are displayed rounded, so a displayed total can differ from the sum of displayed lines by the last digit.",
]
THIN, HAIR, DBL = Side(style="thin"), Side(style="hair"), Side(style="double")


def numfmt(text, d, grouped=True, plain_neg=False):
    """Number format that shows Indian digit grouping, brackets for negatives and an en dash for nil.
    Excel has no Indian grouping of its own, so the pattern is cut to the length of the figure it holds."""
    digits = len(re.sub(r"\D", "", text.split(".")[0])) or 1
    p = "0"
    if grouped and digits > 3:
        p = "##\\," * ((digits - 2) // 2) + "##0"
    p += "." + "0" * d if d else ""
    return f"{p};{p if plain_neg else '(' + p + ')'};\"–\""


def lines_of(text, width_mm, pt, bold=False):
    """Greedy word wrap -> the lines Excel will need, a little on the safe side."""
    out = []
    if "\n" not in str(text) and text_mm(str(text), pt, bold) <= width_mm - 2.0:
        return [str(text)]          # fits as it stands (columns are sized from these same font widths)
    room = max(width_mm - 2.4, 4.0) / 1.03
    for par in str(text).split("\n"):
        cur = ""
        for w in par.split(" "):
            t = (cur + " " + w) if cur else w
            if cur and text_mm(t, pt, bold) > room:
                out.append(cur); cur = w
            else:
                cur = t
        out.append(cur)
    return out


class Sheet:
    def __init__(self, wb, title, pack, draft, one_page, top_mm=None):
        self.ws = ws = wb.create_sheet(title)
        self.ncol = int(R.CONTENT_W / G_MM)
        self.width = self.ncol * G_MM
        for c in range(1, self.ncol + 1):
            ws.column_dimensions[L(c)].width = (G_PX + 0.05) / 7
        self.r = 0; self.y = 0.0; self.page_start = 1; self.title_h = 0.0; self.one_page = one_page
        m = R.MARGIN
        self.page_h = (R.PAGE_H - m["top"] - m["bottom"]) * MM * 0.94     # 6% kept back: Excel and LibreOffice measure rows slightly differently
        ws.page_setup.paperSize = 9; ws.page_setup.orientation = "portrait"
        ws.page_margins.left = m["left"] / 25.4; ws.page_margins.right = m["right"] / 25.4
        ws.page_margins.top = m["top"] / 25.4; ws.page_margins.bottom = m["bottom"] / 25.4
        ws.page_margins.header = 6 / 25.4; ws.page_margins.footer = 7 / 25.4
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 1 if one_page else 0
        ws.sheet_view.showGridLines = False; ws.print_options.gridLines = False
        ent = pack.entity.replace("&", "&&")
        ws.oddFooter.left.text = ent; ws.oddFooter.left.size = 7.5; ws.oddFooter.left.font = FONT
        ws.oddFooter.right.text = "Page &P of &N"; ws.oddFooter.right.size = 7.5; ws.oddFooter.right.font = FONT
        if draft:
            ws.oddHeader.center.text = DRAFT_LINE; ws.oddHeader.center.size = 9; ws.oddHeader.center.font = FONT + ",Bold"

    # ---- geometry
    def bounds(self, off_mm, widths):
        """Grid columns for table columns of the given widths: [(first, last)] 1-based."""
        out, x, prev = [], off_mm, round(off_mm / G_MM)
        for w in widths:
            x += w
            b = min(max(round(x / G_MM), prev + 1), self.ncol)
            out.append((prev + 1, b)); prev = b
        return out

    def room(self, h):
        """Start a new page if the next h points do not fit. -> True when a break was placed."""
        if self.one_page or self.y + h <= self.page_h or self.r < self.page_start:
            return False
        return self.newpage()

    def newpage(self):
        if self.one_page or self.r < self.page_start:
            return False
        self.ws.row_breaks.append(Break(id=self.r))
        self.y = self.title_h; self.page_start = self.r + 1
        return True

    def row(self, h):
        self.r += 1
        self.ws.row_dimensions[self.r].height = round(h, 2)
        self.y += h
        return self.r

    def put(self, r, c0, c1, value, pt, bold=False, italic=False, h="left", v="bottom", fmt=None, indent=0, r1=None):
        c = self.ws.cell(r, c0)
        c.value = value
        c.font = Font(name=FONT, size=pt, bold=bool(bold), italic=bool(italic))
        c.alignment = Alignment(horizontal=h, vertical=v, wrap_text=True, indent=indent)
        if fmt:
            c.number_format = fmt          # texts stay General: Excel prints #### for a Text-format cell over 255 characters
        if c1 > c0 or (r1 and r1 > r):
            self.ws.merge_cells(start_row=r, start_column=c0, end_row=r1 or r, end_column=c1)
        return c

    def line(self, r, c0, c1, side, style=THIN):
        for c in range(c0, c1 + 1):
            cell = self.ws.cell(r, c)
            cell.border = cell.border + Border(**{side: style})

    def text(self, text, pt, bold=False, italic=False, h="left", c0=1, c1=None, lh=1.25, before=0.0, after=0.0, v="top", marker=None):
        """A full-width (or c0..c1) wrapped text; a very long one continues in further rows."""
        c1 = c1 or self.ncol
        ls = lines_of(text, (c1 - c0 + 1) * G_MM, pt, bold)
        first = None
        for k in range(0, len(ls), 30):             # Excel rows stop at 409 pt
            part = ls[k:k + 30]
            last = k + 30 >= len(ls)
            r = self.row(len(part) * pt * lh + (before if k == 0 else 0) + (after if last else 0))
            self.put(r, c0, c1, text if len(ls) <= 30 else " ".join(part), pt, bold, italic, h, v)
            if marker and k == 0:
                self.put(r, 1, c0 - 1, marker, pt, bold, italic, v=v)
            first = first or r
        return first

    def text_h(self, text, pt, bold=False, c0=1, c1=None, lh=1.25, extra=0.0):
        return len(lines_of(text, ((c1 or self.ncol) - c0 + 1) * G_MM, pt, bold)) * pt * lh + extra

    def finish(self, title_rows=0):
        ws = self.ws
        ws.print_area = f"A1:{L(self.ncol)}{max(self.r, 1)}"
        if title_rows:
            ws.print_title_rows = f"1:{title_rows}"


class TablePlan:
    """One table (or one stacked part of a wide one) measured first, written afterwards."""

    def __init__(self, sh, t, widths, pt, pad, lh, off_mm=0.0, face=False, keep_all=False, gap_mm=0.0, reg=None):
        self.sh, self.t, self.pt, self.lh, self.face, self.reg = sh, t, pt, max(lh, 1.2), face, reg
        self.pad = pad * MM * 2; self.gap = gap_mm * MM
        self.n = n = len(t.starts)
        self.cols = sh.bounds(off_mm, widths)
        self.w = widths
        self.hm = head_matrix(t) if t.head else []
        # header row heights (a cell spanning rows needs the rows together)
        hh = [pt * self.lh + self.pad] * len(self.hm)
        deferred = []
        for hi, cells in enumerate(self.hm):
            j = 0
            busy = self._busy(hi)
            for it, span, rs in cells:
                while j in busy:
                    j += 1
                if it is not None:
                    need = len(lines_of(it.text, sum(widths[j:j + span]), pt, True)) * pt * self.lh + self.pad
                    if rs == 1:
                        hh[hi] = max(hh[hi], need)
                    else:
                        deferred.append((hi, rs, need))
                j += span
        for hi, rs, need in deferred:
            have = sum(hh[hi:hi + rs])
            if need > have:
                hh[hi + rs - 1] += need - have
        self.hh = hh; self.head_h = sum(hh)
        # body rows and the groups that must stay on one page
        self.last_line = max((i for i, r in enumerate(t.body) if r.kind != "foot"), default=-1)
        self.bh = [self._row_h(bi, row) for bi, row in enumerate(t.body)]
        self.units = []
        cur = []
        for bi, row in enumerate(t.body):
            cur.append(bi)
            nxt = t.body[bi + 1] if bi + 1 < len(t.body) else None
            glue = keep_all or row.kind in ("caption", "plain") or (nxt is not None and (nxt.kind == "total" or getattr(nxt, "cont", False)))
            if not glue or nxt is None:
                self.units.append(cur); cur = []
        if cur:
            self.units.append(cur)
        self.first_h = self.head_h + (sum(self.bh[i] for i in self.units[0]) if self.units else 0)
        self.total_h = self.head_h + sum(self.bh)

    def _busy(self, hi):
        """Header columns of row hi taken by a cell spanning down from an earlier row."""
        busy = set()
        for a in range(hi):
            j = 0
            ba = self._busy(a)
            for it, span, rs in self.hm[a]:
                while j in ba:
                    j += 1
                if a + rs > hi:
                    busy.update(range(j, j + span))
                j += span
        return busy

    def _kind(self, it, span, j):
        kind = self.t.colkind[it.ci] if it is not None else "text"
        if it is not None and span > 1:
            kind = "label" if it.ci == 0 else ("note" if kind == "note" else "text")
        return kind

    def _indent(self, it, kind):
        return round(min(it.indent, 14) * 0.55 / 2.2) if it.kind == "text" and it.indent and kind == "label" else 0

    def _row_h(self, bi, row):
        h = self.pt * self.lh
        bold_row = row.kind in ("total", "caption")
        j = 0
        for it, span in row_cells(row, self.n):
            if it is not None and it.text:
                kind = self._kind(it, span, j)
                wmm = sum(self.w[j:j + span]) - self._indent(it, kind) * 2.2
                h = max(h, len(lines_of(it.text, wmm, self.pt, bold_row or it.bold)) * self.pt * self.lh)
            j += span
        return h + self.pad + (self.gap if row.gap and bi and self.face else 0)

    def _align(self, it, kind):
        if kind == "note":
            return "center"
        if kind == "label":
            return "left"
        if it.kind != "text":
            return "right" if kind == "num" else "center"
        if kind == "grp" or it.align == "center":
            return "center"
        if kind == "num" or it.align == "right":
            return "right"
        return "left"

    def head(self):
        sh = self.sh
        if not self.hm:
            return
        r0 = sh.r + 1
        for h in self.hh:
            sh.row(h)
        c_first, c_last = self.cols[0][0], self.cols[-1][1]
        under = []
        for hi, cells in enumerate(self.hm):
            j = 0
            busy = self._busy(hi)
            for it, span, rs in cells:
                while j in busy:
                    j += 1
                c0, c1 = self.cols[j][0], self.cols[j + span - 1][1]
                if it is not None:
                    kind = "grp" if span > 1 else self.t.colkind[it.ci]
                    sh.put(r0 + hi, c0, c1, it.text, self.pt, True, it.italic, self._align(it, kind), r1=r0 + hi + rs - 1)
                    if span > 1 and hi + rs < len(self.hm):
                        under.append((r0 + hi + rs - 1, c0, c1))
                j += span
        sh.line(r0, c_first, c_last, "top")
        sh.line(r0 + len(self.hm) - 1, c_first, c_last, "bottom")
        for r, c0, c1 in under:
            sh.line(r, c0, c1, "bottom", HAIR)

    def write(self):
        sh, t = self.sh, self.t
        c_first, c_last = self.cols[0][0], self.cols[-1][1]
        sh.room(self.first_h)
        self.head()
        for ui, unit in enumerate(self.units):
            if ui and sh.room(sum(self.bh[i] for i in unit)):
                self.head()                       # the table runs on: its header again at the top of the new page
            for bi in unit:
                row = t.body[bi]
                if getattr(row, "brk", False) and not self.face and bi and sh.newpage():
                    self.head()
                r = sh.row(self.bh[bi])
                total = row.kind == "total"
                grand = total and self.face and GRAND.match(row.label())
                j = 0
                for it, span in row_cells(row, self.n):
                    c0, c1 = self.cols[j][0], self.cols[j + span - 1][1]
                    if it is not None:
                        kind = self._kind(it, span, j)
                        bold = total or row.kind == "caption" or it.bold
                        if it.kind == "num" and isinstance(it.raw, (int, float)) and not isinstance(it.raw, bool):
                            fmt, val = self.reg(it, (sh.ws.title, f"{L(c0)}{r}"), self.face)
                            sh.put(r, c0, c1, val, self.pt, bold, it.italic, self._align(it, kind), fmt=fmt)
                        elif it.text != "":
                            sh.put(r, c0, c1, it.text, self.pt, bold, it.italic, self._align(it, kind), indent=self._indent(it, kind))
                        if total and it.kind != "text":
                            sh.line(r, c0, c1, "top")
                            if grand:
                                sh.line(r, c0, c1, "bottom", DBL)
                    j += span
                if (bi == self.last_line if self.face else bi == len(t.body) - 1) and not grand:
                    sh.line(r, c_first, c_last, "bottom")


def sign_plan(sh, t, pt, gap_mm, off_mm, avail):
    """-> (height, writer) for a signature block; it stays on one page."""
    if t is None or not t.body:
        return 0.0, lambda: None
    widths = R.sign_widths(t, avail, pt)
    cols = sh.bounds(off_mm, widths)
    n = len(t.starts)
    hs = []
    for row in t.body:
        h = pt * 1.2
        j = 0
        for it, span in row_cells(row, n):
            if it is not None and it.text:
                h = max(h, len(lines_of(it.text, sum(widths[j:j + span]), pt, it.bold)) * pt * 1.2)
            j += span
        hs.append(h if row.items else gap_mm * MM)

    def write():
        sh.room(sum(hs))
        for row, h in zip(t.body, hs):
            r = sh.row(h)
            j = 0
            for it, span in row_cells(row, n):
                if it is not None and it.text:
                    sh.put(r, cols[j][0], cols[j + span - 1][1], it.text, pt, it.bold, h="right" if it.align == "right" else "left", v="top")
                j += span
    return sum(hs), write


def build(pack, book, path, scale=1, dec=None, pairs=(), units_label="", presets=None, draft=False):
    """Write the statements workbook. -> stats dict (see verify)."""
    presets = presets or {}
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "Read me"
    ws.column_dimensions["A"].width = 96
    ws.page_setup.paperSize = 9; ws.page_setup.orientation = "portrait"
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True); ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_view.showGridLines = False
    top = [f"{pack.entity} — financial statements, {units_label}"] + ([DRAFT_LINE] if draft else [])
    for i, line in enumerate(top + NOTICE, 1):
        c = ws.cell(i, 1, line); c.alignment = Alignment(wrap_text=True, vertical="top")
        c.font = Font(name=FONT, bold=i <= len(top) or line == NOTICE[3], size=14 if i == 1 else 11, color="C00000" if draft and i == 2 else "000000")
        ws.row_dimensions[i].height = 15 * (1 + len(line) // 95) + 6
    ws.print_area = f"A1:A{len(top) + len(NOTICE)}"

    cellmap, items, faces, tiny = {}, {}, [], set()

    def reg(it, where, face):
        """Remember where a figure went. -> (number format, value)."""
        scaled = it.money and scale != 1
        d = dec if scaled else (it.dec or 0)
        val = it.raw / scale if scaled else it.raw
        if abs(val) < 1e-9:
            val = 0                      # binary residue of a sum that is nil
        if it.src not in cellmap:
            cellmap[it.src] = where; items[it.src] = it
            if face:
                faces.append(it.src)
        plain = val < 0 and not it.text.startswith("(")       # an amount that rounds to nil prints without brackets
        if plain:
            tiny.add(it.src)
        return numfmt(it.text, d, getattr(it, "grouped", True) is not False, plain), val

    notes = None
    order = []
    for sec in pack.sections:
        if sec.key in SHEET:
            pt, pad, gap, sgap, lh = presets.get(sec.key) or R.PRESETS[3]
            sh = Sheet(wb, SHEET[sec.key], pack, draft, one_page=True)
            order.append((sec.key, sh.ws.title))
            for i, line in enumerate(sec.head_lines):
                last = i == len(sec.head_lines) - 1
                if i == 0:
                    sh.text(line, pt * 1.22, True, lh=1.2)
                elif last:
                    sh.text(line, pt * 1.08, True, lh=1.25, before=2)
                else:
                    sh.text(line, pt * 0.86, lh=1.2)
            for b in sec.blocks:
                if b.kind == "units":
                    sh.text(b.text, pt * 0.9, italic=True, h="right", lh=1.2, before=2, v="bottom")
                elif b.kind == "table":
                    t = b.table
                    for row in t.body:
                        if row.kind == "textrow" and SEE.match(row.label()):
                            row.kind = "foot"
                    w = widths_for(t, R.CONTENT_W, pt) or [R.CONTENT_W / len(t.starts)] * len(t.starts)
                    TablePlan(sh, t, w, pt, pad, lh, face=True, keep_all=True, gap_mm=gap, reg=reg).write()
                    sh.row(2)
                elif b.kind == "para":
                    sh.text(b.text, pt, bold=b.bold, lh=lh, before=1, after=1)
                elif b.kind == "heading":
                    sh.text(((b.num + " ") if b.num else "") + b.text, pt, bold=True, lh=lh, before=1, after=1)
            sign_plan(sh, sec.sign, pt, sgap, 0.0, R.CONTENT_W)[1]()
            sh.finish()
            continue
        if notes is None:
            notes = sh = Sheet(wb, "Notes", pack, draft, one_page=False)
            order.append(("notes", "Notes"))
            sh.text(pack.entity, 11, True, lh=1.2)
            r = sh.text(NOTES_TITLE, 9.5, lh=1.2, after=2)
            sh.line(r, 1, sh.ncol, "bottom")
            sh.row(6)
            sh.title_h = sh.y; title_rows = sh.r
        sh = notes
        g = round(NOTE_GUTTER / G_MM)                 # grid columns of the note-number gutter
        off = g * G_MM
        avail = sh.width - off
        pt, lh = NOTES_PT, 1.25
        ucols = round(30 / G_MM)                      # the units caption sits at the right end of a heading line
        blocks = sec.blocks

        def plans(b):
            tpt, parts = layout(b.table, avail, [NOTES_PT, FLOOR_PT])
            return tpt, [(p, TablePlan(sh, p, w, tpt, 0.45, 1.22, off_mm=off, keep_all=len(p.body) <= 12, reg=reg)) for p, w in parts]

        def need(b, depth=0):
            """Height the block wants on the same page as the heading above it."""
            if b is None:
                return 0.0
            if b.kind == "heading" and depth < 3:        # a heading directly under a heading: keep the run with what follows
                k = blocks.index(b)
                return sh.text_h(b.text, pt, True, c0=g + 1, lh=lh, extra=12) + need(blocks[k + 1] if k + 1 < len(blocks) else None, depth + 1)
            if b.kind == "table":
                tpt, ps = plans(b)
                if not ps:
                    return 0.0
                p, pl = ps[0]
                return (pl.total_h if len(p.body) <= 12 and len(ps) == 1 else pl.first_h) + (tpt * 1.2 if p.wide_part else 0)
            if b.kind == "para":
                return min(sh.text_h(b.text, pt, b.bold, c0=g + 1), 5 * pt * lh)
            return pt * lh
        for i, b in enumerate(blocks):
            nxt = blocks[i + 1] if i + 1 < len(blocks) else None
            if getattr(b, "brk", False):
                sh.newpage()
            if b.kind == "heading":
                c1 = sh.ncol - (ucols if b.units else 0)
                h = sh.text_h(b.text, pt, True, c0=g + 1, c1=c1, lh=lh, extra=12)
                sh.room(h + need(nxt))
                r = sh.text(b.text, pt, True, c0=g + 1, c1=c1, lh=lh, before=9, after=3, v="bottom", marker=b.num or None)
                if b.units:
                    sh.put(r, c1 + 1, sh.ncol, b.units, pt * 0.9, italic=True, h="right")
            elif b.kind == "para":
                h = sh.text_h(b.text, pt, b.bold, c0=g + 1, lh=lh, extra=4)
                sh.room(min(h, 6 * pt * lh) + (need(nxt) if b.bold else 0))
                sh.text(b.text, pt, b.bold, b.italic, c0=g + 1, lh=lh, before=1, after=3, marker=b.marker or None)
            elif b.kind == "units":
                sh.room(pt * 1.2 + need(nxt))
                sh.text(b.text, pt * 0.9, italic=True, h="right", lh=1.2, v="bottom")
            elif b.kind == "table":
                tpt, ps = plans(b)
                for p, pl in ps:
                    if p.wide_part:
                        sh.room(tpt * 1.2 + pl.first_h)
                        sh.text(f"Part {p.wide_part[0]} of {p.wide_part[1]}", tpt * 0.85, italic=True, c0=g + 1, lh=1.2)
                    if len(p.body) <= 12:
                        sh.room(pl.total_h)
                    pl.write()
                    sh.row(5)
        if sec.sign:
            sh.row(6)
            sign_plan(sh, sec.sign, pt, 12, off, avail)[1]()
            sh.row(6)
    if notes is not None:
        notes.finish(title_rows)

    def ref(src, home):
        sh, a = cellmap[src]
        return a if sh == home else f"'{sh}'!{a}"

    stats = dict(sums=0, links=0, kept_value=0, checks=0)
    formulas = []
    # note and statement totals that the utility adds from printed lines -> the same sum here
    for src, it in items.items():
        comps = parse_sum(it.formula) if it.formula else None
        if not comps or len(comps) < 2 or src in tiny:
            continue
        sh = book.sheets[src.split("!")[0]]
        terms, ok, tot = [], True, 0.0
        for sign, rr, cc in comps:
            v = sh.val(rr, cc)
            if not isinstance(v, (int, float)) or isinstance(v, bool):
                continue
            tot += sign * v
            cref = sh.ref(rr, cc)
            if cref in cellmap:
                terms.append(("+" if sign > 0 else "-") + ref(cref, cellmap[src][0]))
            elif abs(v) > 1e-9:
                ok = False          # a component that is not printed: keep the utility's figure as a value
        if ok and terms and abs(tot - it.raw) < 1e-6 * max(1.0, abs(it.raw)) + 1e-6:
            # rounded to 6 places so that a sum that is nil shows the dash and not the residue of binary arithmetic
            formulas.append((src, "=ROUND(" + "".join(terms).lstrip("+") + ",6)")); stats["sums"] += 1
        else:
            stats["kept_value"] += 1
    summed = {s for s, _ in formulas}
    # a statement line that agrees with one note figure points at it
    for p in pairs:
        if p["kind"] == "face" and len(p["a"]) == 1 and len(p["b"]) == 1 and p["a"][0] in cellmap and p["b"][0] in cellmap \
                and p["a"][0] not in summed and p["a"][0] not in tiny:
            a, b = items[p["a"][0]], items[p["b"][0]]
            if a.money != b.money and scale != 1:
                continue
            # only where the two cells hold the same stored amount: a statement cell the utility rounded must not be
            # swapped for its unrounded note figure, or the totals above it would re-add to a different figure
            if quant(a.raw, 6) == quant(b.raw, 6):
                formulas.append((p["a"][0], "=" + ref(p["b"][0], cellmap[p["a"][0]][0]))); summed.add(p["a"][0]); stats["links"] += 1
    for src, f in formulas:
        sh, a = cellmap[src]
        wb[sh][a].value = f
    # tie-outs as formulas
    ws = wb.create_sheet("Checks")
    ws.page_setup.paperSize = 9; ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True); ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.print_title_rows = "2:2"
    for j, (h, w) in enumerate((("Tie-out", 95), ("First figure", 18), ("Second figure", 18), ("Difference", 16), ("Result", 16)), 1):
        c = ws.cell(2, j, h); c.font = Font(name=FONT, bold=True); c.fill = PatternFill("solid", fgColor="E7E6E6")
        ws.column_dimensions[L(j)].width = w
    ws.cell(1, 1, "Tie-outs of the print pack as formulas (a working sheet; leave it out when printing the set)").font = Font(name=FONT, bold=True)
    r = 3
    for p in pairs:
        if not all(s in cellmap for s in p["a"] + p["b"]):
            continue
        tol = 0.5 * p["unit"] / scale
        ws.cell(r, 1, p["label"]).alignment = Alignment(wrap_text=True, vertical="top")
        ws.cell(r, 2, "=" + "+".join(ref(s, "Checks") for s in p["a"]))
        ws.cell(r, 3, "=" + "+".join(ref(s, "Checks") for s in p["b"]))
        ws.cell(r, 4, f"=B{r}-C{r}")
        ws.cell(r, 5, f'=IF(ABS(D{r})<={tol + 1e-9:.9f},"Agrees",IF(ABS(D{r})<={10 * tol + 1e-9:.9f},"Within rounding","DIFFERENCE"))')
        for j in (2, 3, 4):
            ws.cell(r, j).number_format = "#,##0.00;(#,##0.00);\\-"
        r += 1; stats["checks"] += 1
    ws.print_area = f"A1:E{max(r - 1, 2)}"
    wb.save(path)
    stats["cells"] = dict(cellmap)
    stats["face_cells"] = [(s, cellmap[s]) for s in faces]
    stats["formula_cells"] = [cellmap[s] for s, _ in formulas] + [("Checks", f"{c}{i}") for i in range(3, r) for c in "BCDE"]
    stats["order"] = order
    return stats


def _soffice(src, fmt, outdir):
    prof = (bh_read.CACHE / "lo_profile").resolve().as_uri()
    r = subprocess.run([bh_read.soffice(), f"-env:UserInstallation={prof}", "--headless", "--convert-to", fmt,
                        "--outdir", str(outdir), str(src)], capture_output=True, text=True, timeout=600)
    made = Path(outdir) / (Path(src).stem + "." + fmt.split(":")[0])
    return made if made.exists() else None, (r.stderr.strip() or r.stdout.strip())


def _norm(s):
    return " ".join(str(s).split())


def model_lines(pack):
    """Everything the pack prints, straight from the model: (texts, figures, note numbers)."""
    texts, figs, notes = [], [], []
    for sec in pack.sections:
        texts += [_norm(x) for x in sec.head_lines] if sec.key in SHEET else []
        for b in sec.blocks:
            if b.kind == "heading":
                texts.append(_norm(b.text))
                if b.num:
                    if sec.key in SHEET:
                        texts[-1] = _norm(b.num + " " + b.text)
                    else:
                        texts.append(_norm(b.num))
                        if getattr(b, "level", 1) == 1 and re.fullmatch(r"\d+", b.num.strip()):
                            notes.append(b.num.strip())
                if getattr(b, "units", None) and sec.key not in SHEET:
                    texts.append(_norm(b.units))
            elif b.kind in ("para", "units"):
                texts.append(_norm(b.text))
                if getattr(b, "marker", None):
                    texts.append(_norm(b.marker))
            elif b.kind == "table":
                texts += [_norm(it.text) for row in b.table.head for it in row.items if _norm(it.text)]
                for row in b.table.body:
                    for it in row.items:
                        if it.kind == "num" and isinstance(it.raw, (int, float)) and not isinstance(it.raw, bool):
                            figs.append(it.text)
                        elif _norm(it.text):
                            texts.append(_norm(it.text))
        if sec.sign:
            texts += [_norm(it.text) for row in sec.sign.body for it in row.items if _norm(it.text)]
    return texts, figs, notes


def verify(path, pack, stats, scale=1, dec=None, keep_pdf_dir=None):
    """Recalculate through LibreOffice, read back, and convert to PDF.
    -> dict(errors, mismatches, missing, counts, pdf=..., n_formulas, n_faces, diffs)"""
    res = dict(errors=[], mismatches=[], missing=[], n_formulas=len(stats["formula_cells"]), n_faces=len(stats["face_cells"]),
               diffs=0, counts={}, pdf=None)
    with tempfile.TemporaryDirectory() as td:
        work = Path(td) / "in.xlsx"; shutil.copyfile(path, work)
        out = Path(td) / "out"; out.mkdir()
        made, msg = _soffice(work, "xlsx", out)
        if not made:
            res["errors"].append("LibreOffice could not recalculate the workbook: " + msg)
            return res
        wb = openpyxl.load_workbook(made, data_only=True)
        mine = openpyxl.load_workbook(path)               # number formats as written here
        for sh, a in stats["formula_cells"]:
            v = wb[sh][a].value
            if v is None or (isinstance(v, str) and v.startswith("#")):
                res["errors"].append(f"{sh}!{a}: {v!r}")
        by = {}
        for sec in pack.sections:
            for b in sec.blocks:
                if b.kind == "table":
                    for row in b.table.body:
                        for it in row.items:
                            by[it.src] = it
        # every figure, wherever it sits, equals the printed one
        for src, (sh, a) in stats["cells"].items():
            it = by.get(src); v = wb[sh][a].value
            if it is None:
                continue
            d = dec if (it.money and scale != 1) else (it.dec or 0)
            if not isinstance(v, (int, float)) or quant(v, d) != shown(it, scale, dec):
                res["mismatches"].append(f"{sh}!{a} ({src}): workbook {v!r}, printed {it.text}")
        res["diffs"] = sum(1 for row in wb["Checks"].iter_rows(min_row=3, values_only=True) if row[4] == "DIFFERENCE")
        # completeness, read from the file and not from the writer's own bookkeeping:
        # every text and every figure of the model must be in the sheets, and the notes must all be there
        have_t, have_f, long_text, col_a = Counter(), Counter(), [], []
        for name in [n for _, n in stats["order"]]:
            for row, frow in zip(wb[name].iter_rows(), mine[name].iter_rows()):
                for c, f in zip(row, frow):
                    v = c.value
                    if v is None or v == "":
                        continue
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        first = f.number_format.split(";")[0]
                        m = re.search(r"\.(0+)", first)
                        t = fmt_amount(v, len(m.group(1)) if m else 0, "," in first)
                        if v < 0 and f.number_format.split(";")[1][:1] != "(":
                            t = t.strip("()")
                        have_f[t] += 1
                    else:
                        have_t[_norm(v)] += 1; long_text.append(_norm(v))
                        if c.column == 1 and name == "Notes":
                            col_a.append(_norm(v))
        big = " ".join(long_text)
        texts, figs, notes = model_lines(pack)
        miss_t = [t for t, k in Counter(texts).items() if have_t[t] < k and not (have_t[t] == 0 and t in big)]
        miss_f = [t for t, k in Counter(figs).items() if have_f[t] < k]
        miss_n = [n for n in notes if n not in col_a]
        res["counts"] = dict(texts=len(texts), figures=len(figs), notes=len(notes), notes_found=len(notes) - len(miss_n),
                             texts_missing=len(miss_t), figures_missing=len(miss_f))
        res["missing"] = [f"text not in the workbook: {t[:90]!r}" for t in miss_t] + [f"figure not in the workbook: {t}" for t in miss_f] + \
                         [f"note {n} not in the Notes sheet" for n in miss_n]
        # the print itself
        pdf, msg = _soffice(work, "pdf", out)
        if not pdf:
            res["errors"].append("LibreOffice could not convert the workbook to PDF for the print check: " + msg)
            return res
        import pymupdf as fitz
        doc = fitz.open(pdf)
        pages = [_norm(p.get_text()) for p in doc]
        words = Counter(w for p in doc for w in p.get_text().split())
        doc.close()
        info = dict(pages=len(pages), face={}, hashes=sum(1 for w in words if w.startswith("###")))
        at = 1 if pages and NOTICE[0] in pages[0] else 0
        starts = []
        for sec in [s for s in pack.sections if s.key in SHEET]:
            title = _norm(sec.head_lines[-1]) if sec.head_lines else ""
            pg = next((i for i in range(at, len(pages)) if title and title in pages[i]), None)
            starts.append((sec.key, pg)); at = pg + 1 if pg is not None else at
        notes_at = next((i for i in range(at, len(pages)) if NOTES_TITLE in pages[i] or "Tie-outs of the print pack" in pages[i]), len(pages))
        for k, (key, pg) in enumerate(starts):
            nxt = next((x for _, x in starts[k + 1:] if x is not None), notes_at)
            info["face"][key] = (pg + 1, nxt - pg) if pg is not None else (None, None)
        last_notes = max((i for i, p in enumerate(pages) if NOTES_TITLE in p), default=None)
        info["notes"] = (notes_at + 1, last_notes + 1) if last_notes is not None and notes_at < len(pages) else None
        info["print_missing"] = [t for t, k in Counter(figs).items() if words[t] < k]
        res["pdf"] = info
        for key, (pg, used) in info["face"].items():
            if used != 1:
                res["errors"].append(f"{SHEET[key]} prints on {used} pages in the workbook (it must be one)")
        if info["hashes"]:
            res["errors"].append(f"{info['hashes']} cell(s) print as #### (column too narrow)")
        res["missing"] += [f"figure not legible in the workbook's print: {t}" for t in info["print_missing"]]
        if keep_pdf_dir:
            Path(keep_pdf_dir).mkdir(parents=True, exist_ok=True)
            shutil.copyfile(pdf, Path(keep_pdf_dir) / (Path(path).stem + ".pdf"))
            info["file"] = str(Path(keep_pdf_dir) / (Path(path).stem + ".pdf"))
    return res
