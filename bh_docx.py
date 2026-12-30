"""Word output built from the same model and the same column layout as the HTML."""
import shutil
import subprocess
import tempfile
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

import bh_render as R
from bh_render import (PRESETS, NOTE_GUTTER, NOTES_PT, FLOOR_PT, GRAND, SEE, layout, widths_for,
                       row_cells, head_matrix)

WORD_FONT = "Calibri"      # metric twin of the PDF's Carlito, present wherever Word is installed


def _el(tag, **attrs):
    e = OxmlElement(tag)
    for k, v in attrs.items():
        e.set(qn(k), str(v))
    return e


def cell_borders(cell, **edges):
    """edges: top/bottom = (style, eighths of a point)"""
    tcPr = cell._tc.get_or_add_tcPr()
    b = tcPr.find(qn("w:tcBorders"))
    if b is None:
        b = _el("w:tcBorders"); tcPr.append(b)
    for edge in ("top", "left", "bottom", "right"):
        if edge in edges:
            old = b.find(qn("w:" + edge))
            if old is not None:
                b.remove(old)
            style, sz = edges[edge]
            b.append(_el("w:" + edge, **{"w:val": style, "w:sz": sz, "w:space": 0, "w:color": "000000"}))
    # schema order inside tcBorders is top,left,bottom,right
    order = {"top": 0, "left": 1, "bottom": 2, "right": 3}
    for child in sorted(list(b), key=lambda c: order.get(c.tag.split("}")[1], 9)):
        b.remove(child); b.append(child)


def row_flags(row, header=False, height_mm=None):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(_el("w:cantSplit"))
    if header:
        trPr.append(_el("w:tblHeader"))
    if height_mm:
        trPr.append(_el("w:trHeight", **{"w:val": int(height_mm * 56.7), "w:hRule": "exact"}))


def table_setup(table, widths, pad_mm, indent_mm=0.0):
    tblPr = table._tbl.tblPr
    for tag in ("w:tblStyle", "w:tblW", "w:tblInd", "w:tblLayout", "w:tblCellMar", "w:tblLook"):
        old = tblPr.find(qn(tag))
        if old is not None:
            tblPr.remove(old)
    tblPr.append(_el("w:tblW", **{"w:w": int(sum(widths) * 56.7), "w:type": "dxa"}))
    if indent_mm:
        tblPr.append(_el("w:tblInd", **{"w:w": int(indent_mm * 56.7), "w:type": "dxa"}))
    tblPr.append(_el("w:tblLayout", **{"w:type": "fixed"}))
    mar = _el("w:tblCellMar")
    for edge, mm in (("top", pad_mm), ("left", 1.3), ("bottom", pad_mm), ("right", 1.3)):
        mar.append(_el("w:" + edge, **{"w:w": int(mm * 56.7), "w:type": "dxa"}))
    tblPr.append(mar)
    grid = table._tbl.tblGrid
    for i, gc in enumerate(grid.findall(qn("w:gridCol"))):
        gc.set(qn("w:w"), str(int(widths[i] * 56.7)))


def fmt_par(p, pt, lh=1.2, align=None, keep=False, before=0, after=0):
    f = p.paragraph_format
    f.space_before = Pt(before); f.space_after = Pt(after)
    f.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    f.line_spacing = Pt(round(pt * lh, 2))
    f.keep_with_next = keep
    if align:
        p.alignment = align
    return p


def add_text(p, text, pt, bold=False, italic=False):
    parts = str(text).split("\n")
    for i, part in enumerate(parts):
        r = p.add_run(part)
        r.font.size = Pt(pt); r.bold = bold; r.italic = italic
        if i < len(parts) - 1:
            r.add_break()
    return p


def field(p, code, pt):
    for kind, text in (("begin", None), (None, code), ("separate", None), (None, "1"), ("end", None)):
        r = p.add_run()
        r.font.size = Pt(pt); r.font.color.rgb = RGBColor(0x44, 0x44, 0x44)
        if kind:
            r._r.append(_el("w:fldChar", **{"w:fldCharType": kind}))
        elif text == code:
            it = _el("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = f" {code} "
            r._r.append(it)
        else:
            t = OxmlElement("w:t"); t.text = text; r._r.append(t)


def footer(part, entity):
    p = part.paragraphs[0] if part.paragraphs else part.add_paragraph()
    p.style = "Normal"      # the Footer style carries its own centre/right tabs
    for r in list(p.runs):
        r._r.getparent().remove(r._r)
    p.paragraph_format.tab_stops.add_tab_stop(Mm(R.CONTENT_W), WD_TAB_ALIGNMENT.RIGHT)
    r = p.add_run(entity + "\tPage "); r.font.size = Pt(7.5); r.font.color.rgb = RGBColor(0x44, 0x44, 0x44)
    field(p, "PAGE", 7.5)
    r = p.add_run(" of "); r.font.size = Pt(7.5); r.font.color.rgb = RGBColor(0x44, 0x44, 0x44)
    field(p, "NUMPAGES", 7.5)


def para_border_bottom(p):
    pPr = p._p.get_or_add_pPr()
    bd = _el("w:pBdr")
    bd.append(_el("w:bottom", **{"w:val": "single", "w:sz": 5, "w:space": 2, "w:color": "000000"}))
    pPr.append(bd)


class Builder:
    def __init__(self, pack, presets, draft=False):
        self.pack = pack; self.presets = presets; self.draft = draft
        self.doc = Document()
        # a justified line that ends in a manual break (multi-line workbook cell) is not stretched
        st = self.doc.settings.element; c = st.find(qn("w:compat"))
        if c is None:
            c = OxmlElement("w:compat"); st.append(c)
        c.insert(0, OxmlElement("w:doNotExpandShiftReturn"))
        st = self.doc.styles["Normal"]
        st.font.name = WORD_FONT; st.font.size = Pt(NOTES_PT)
        rpr = st.element.get_or_add_rPr()
        rf = rpr.find(qn("w:rFonts"))
        if rf is None:
            rf = _el("w:rFonts"); rpr.append(rf)
        for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            rf.set(qn(a), WORD_FONT)
        body = self.doc.element.body
        for p in list(body.findall(qn("w:p"))):
            body.remove(p)
        self.first = True

    def page_setup(self, sec, top=None):
        top = top or R.MARGIN["top"]
        sec.page_width = Mm(210); sec.page_height = Mm(297)
        sec.left_margin = Mm(R.MARGIN["left"]); sec.right_margin = Mm(R.MARGIN["right"])
        sec.top_margin = Mm(top); sec.bottom_margin = Mm(R.MARGIN["bottom"])
        sec.header_distance = Mm(8); sec.footer_distance = Mm(7)

    # ---- tables
    def table(self, t, widths, pt, pad, lh, indent=0.0, face=False, keep_all=False):
        doc = self.doc
        n = len(t.starts)
        nrows = len(t.head) + len(t.body)
        if n == 0 or nrows == 0:
            return
        table = doc.add_table(rows=nrows, cols=n)
        table.autofit = False
        table.alignment = WD_TABLE_ALIGNMENT.LEFT
        table_setup(table, widths, pad, indent)
        rows = list(table.rows)
        grid = [list(r.cells) for r in rows]
        for r in rows:
            for j, c in enumerate(r.cells):
                c.width = Mm(widths[j])

        def put(ri, j, span, rs, it, kind, bold=False, keep=False):
            c = grid[ri][j]
            if span > 1 or rs > 1:
                c = c.merge(grid[ri + rs - 1][j + span - 1])
            c.vertical_alignment = WD_ALIGN_VERTICAL.BOTTOM  # as in the PDF: figures sit on the last line of a wrapped label
            p = c.paragraphs[0]
            align = None
            if it is not None:
                if kind == "note":
                    align = WD_ALIGN_PARAGRAPH.CENTER
                elif kind == "label":
                    align = None
                elif it.kind != "text":
                    align = WD_ALIGN_PARAGRAPH.RIGHT if kind == "num" else WD_ALIGN_PARAGRAPH.CENTER
                elif kind == "grp" or (kind != "label" and it.align == "center"):
                    align = WD_ALIGN_PARAGRAPH.CENTER
                elif kind == "num" or (kind != "label" and it.align == "right"):
                    align = WD_ALIGN_PARAGRAPH.RIGHT
                add_text(p, it.text, pt, bold or it.bold, it.italic)
                if it.kind == "text" and it.indent and kind == "label":
                    p.paragraph_format.left_indent = Mm(min(it.indent, 14) * 0.55)
            fmt_par(p, pt, lh, align, keep)
            return c

        hm = head_matrix(t)
        for hi, cells in enumerate(hm):
            row_flags(rows[hi], header=True)
            j = 0
            for it, span, rs in cells:
                while j < n and grid[hi][j] is None:
                    j += 1
                kind = "grp" if span > 1 else (t.colkind[it.ci] if it is not None else "text")
                c = put(hi, j, span, rs, it, kind, bold=True, keep=True)
                edges = {}
                if hi == 0:
                    edges["top"] = ("single", 5)
                if hi + rs == len(hm):
                    edges["bottom"] = ("single", 5)
                elif span > 1 and it is not None:
                    edges["bottom"] = ("single", 3)
                cell_borders(c, **edges)
                for a in range(hi, hi + rs):
                    for b in range(j, j + span):
                        if (a, b) != (hi, j):
                            grid[a][b] = None
                j += span
        last_line = max((i for i, r in enumerate(t.body) if r.kind != "foot"), default=-1)
        for bi, row in enumerate(t.body):
            ri = len(t.head) + bi
            row_flags(rows[ri])
            nxt = t.body[bi + 1] if bi + 1 < len(t.body) else None
            keep = keep_all or row.kind in ("caption", "plain") or (nxt is not None and (nxt.kind == "total" or getattr(nxt, "cont", False)))
            total = row.kind == "total"
            grand = total and face and GRAND.match(row.label())
            j = 0
            for it, span in row_cells(row, n):
                kind = t.colkind[it.ci] if it is not None else "text"
                if it is not None and span > 1:
                    kind = "label" if it.ci == 0 else ("note" if kind == "note" else "text")
                c = put(ri, j, span, 1, it, kind, bold=total or row.kind == "caption", keep=keep)
                edges = {}
                if total and it is not None and it.kind != "text":
                    edges["top"] = ("single", 4)
                    if grand:
                        edges["bottom"] = ("double", 4)
                if (bi == last_line if face else bi == len(t.body) - 1) and not grand:
                    edges["bottom"] = ("single", 5)
                if j == 0 and getattr(row, "brk", False) and not face and bi:
                    c.paragraphs[0].paragraph_format.page_break_before = True
                if row.gap and bi and face:
                    c.paragraphs[0].paragraph_format.space_before = Pt(self.cur_gap * 2.835)
                if edges:
                    cell_borders(c, **edges)
                j += span
        return table

    def sign(self, t, pt, lh, gap_mm, indent=0.0, avail=None):
        avail = avail or R.CONTENT_W
        if t is None or not t.body:
            return
        n = len(t.starts)
        widths = R.sign_widths(t, avail, pt)
        table = self.doc.add_table(rows=len(t.body), cols=n)
        table.autofit = False
        table_setup(table, widths, 0.1, indent)
        for ri, (row, trow) in enumerate(zip(t.body, table.rows)):
            cells = list(trow.cells)
            for j, c in enumerate(cells):
                c.width = Mm(widths[j])
            last = ri == len(t.body) - 1
            if not row.items:
                row_flags(trow, height_mm=gap_mm)
                for c in cells:
                    fmt_par(c.paragraphs[0], pt, lh, keep=True)
                continue
            row_flags(trow)
            j = 0
            for it, span in row_cells(row, n):
                c = cells[j]
                if span > 1:
                    c = c.merge(cells[j + span - 1])
                p = c.paragraphs[0]
                if it is not None:
                    add_text(p, it.text, pt, it.bold)
                fmt_par(p, pt, lh, WD_ALIGN_PARAGRAPH.RIGHT if it is not None and it.align == "right" else None, keep=not last)
                j += span
            for c in cells:
                for p in c.paragraphs:
                    p.paragraph_format.keep_with_next = not last

    # ---- statements
    def face(self, sec, preset):
        pt, pad, gap, sgap, lh = preset
        self.cur_gap = gap
        doc = self.doc
        for i, line in enumerate(sec.head_lines):
            p = doc.add_paragraph()
            last = i == len(sec.head_lines) - 1
            if i == 0:
                add_text(p, line, pt * 1.22, bold=True)
                fmt_par(p, pt * 1.22, 1.15, keep=True)
                if not self.first:
                    p.paragraph_format.page_break_before = True
                self.first = False
            elif last:
                add_text(p, line, pt * 1.08, bold=True); fmt_par(p, pt * 1.08, 1.2, keep=True, before=2)
            else:
                add_text(p, line, pt * 0.86); fmt_par(p, pt * 0.86, 1.15, keep=True)
        for b in sec.blocks:
            if b.kind == "units":
                p = doc.add_paragraph(); add_text(p, b.text, pt * 0.9, italic=True)
                fmt_par(p, pt * 0.9, 1.15, WD_ALIGN_PARAGRAPH.RIGHT, keep=True, before=2)
            elif b.kind == "table":
                t = b.table
                for row in t.body:
                    if row.kind == "textrow" and SEE.match(row.label()):
                        row.kind = "foot"
                w = widths_for(t, R.CONTENT_W, pt) or [R.CONTENT_W / len(t.starts)] * len(t.starts)
                self.table(t, w, pt, pad, lh, face=True, keep_all=True)
                self.spacer(1.5).paragraph_format.keep_with_next = True
            elif b.kind in ("para", "heading"):
                p = doc.add_paragraph(); add_text(p, b.text, pt, bold=getattr(b, "bold", True))
                fmt_par(p, pt, lh, WD_ALIGN_PARAGRAPH.JUSTIFY if b.kind == "para" and not b.bold else None, keep=True, before=1, after=1)
        self.sign(sec.sign, pt, 1.15, sgap)

    def spacer(self, pt):
        p = self.doc.add_paragraph()
        f = p.paragraph_format
        f.space_before = Pt(0); f.space_after = Pt(0); f.line_spacing_rule = WD_LINE_SPACING.EXACTLY; f.line_spacing = Pt(max(pt, 1))
        f.keep_with_next = False
        return p

    # ---- notes
    def notes(self, sections):
        doc = self.doc
        title = "Notes forming part of the Financial Statements"
        sec = doc.add_section(WD_SECTION.NEW_PAGE)
        self.page_setup(sec, top=24)
        sec.different_first_page_header_footer = True
        for part, suffix in ((sec.first_page_header, ""), (sec.header, " (continued)")):
            part.is_linked_to_previous = False
            p = part.paragraphs[0]
            if self.draft:
                add_text(p, "DRAFT — subject to unresolved checks; not for signature", 9, bold=True)
                fmt_par(p, 9, 1.2, WD_ALIGN_PARAGRAPH.CENTER)
                p = part.add_paragraph()
            add_text(p, self.pack.entity, 11, bold=True); fmt_par(p, 11, 1.15)
            p2 = part.add_paragraph(); add_text(p2, title + suffix, 9.5); fmt_par(p2, 9.5, 1.15, after=6)
            para_border_bottom(p2)
        for part in (sec.first_page_footer, sec.footer):
            part.is_linked_to_previous = False
            footer(part, self.pack.entity)
        avail = R.CONTENT_W - NOTE_GUTTER
        pt, lh = NOTES_PT, 1.25
        for s in sections:
            blocks = s.blocks
            for i, b in enumerate(blocks):
                nxt = blocks[i + 1] if i + 1 < len(blocks) else None
                if b.kind == "heading":
                    p = doc.add_paragraph()
                    f = p.paragraph_format
                    f.left_indent = Mm(NOTE_GUTTER); f.first_line_indent = Mm(-NOTE_GUTTER)
                    f.tab_stops.add_tab_stop(Mm(NOTE_GUTTER)); f.tab_stops.add_tab_stop(Mm(R.CONTENT_W), WD_TAB_ALIGNMENT.RIGHT)
                    add_text(p, (b.num or "") + "\t" + b.text, pt, bold=True)
                    if b.units:
                        add_text(p, "\t" + b.units, pt * 0.9, italic=True)
                    fmt_par(p, pt, lh, keep=True, before=9, after=3)
                    p.paragraph_format.page_break_before = bool(getattr(b, "brk", False))
                elif b.kind == "para":
                    p = doc.add_paragraph()
                    f = p.paragraph_format
                    f.left_indent = Mm(NOTE_GUTTER)
                    if b.marker:
                        f.first_line_indent = Mm(-NOTE_GUTTER); f.tab_stops.add_tab_stop(Mm(NOTE_GUTTER))
                        add_text(p, b.marker + "\t" + b.text, pt, bold=b.bold, italic=b.italic)
                    else:
                        add_text(p, b.text, pt, bold=b.bold, italic=b.italic)
                    fmt_par(p, pt, lh, None if b.bold else WD_ALIGN_PARAGRAPH.JUSTIFY,
                            keep=bool(b.bold and nxt is not None), before=2, after=3)
                    p.paragraph_format.page_break_before = bool(getattr(b, "brk", False))
                elif b.kind == "table":
                    tpt, parts = layout(b.table, avail, [NOTES_PT, FLOOR_PT])
                    for part, w in parts:
                        if part.wide_part:
                            p = doc.add_paragraph(); p.paragraph_format.left_indent = Mm(NOTE_GUTTER)
                            add_text(p, f"Part {part.wide_part[0]} of {part.wide_part[1]}", tpt * 0.85, italic=True)
                            fmt_par(p, tpt * 0.85, 1.15, keep=True)
                        self.table(part, w, tpt, 0.45, 1.22, indent=NOTE_GUTTER, keep_all=len(part.body) <= 12)
                        self.spacer(4)
                elif b.kind == "units":
                    p = doc.add_paragraph(); add_text(p, b.text, pt * 0.9, italic=True)
                    fmt_par(p, pt * 0.9, 1.15, WD_ALIGN_PARAGRAPH.RIGHT, keep=True)
            if s.sign:
                self.spacer(6)
                self.sign(s.sign, pt, 1.15, 12, indent=NOTE_GUTTER, avail=avail)
                self.spacer(6)

    def build(self, path):
        doc = self.doc
        sec0 = doc.sections[0]
        self.page_setup(sec0)
        footer(sec0.footer, self.pack.entity)
        if self.draft:
            p = sec0.header.paragraphs[0]
            add_text(p, "DRAFT — subject to unresolved checks; not for signature", 9, bold=True)
            fmt_par(p, 9, 1.2, WD_ALIGN_PARAGRAPH.CENTER)
        faces = [s for s in self.pack.sections if s.key in ("bs", "pl", "cfs")]
        notes = [s for s in self.pack.sections if s.key not in ("bs", "pl", "cfs")]
        for s in faces:
            self.face(s, self.presets[s.key])
        if notes:
            self.notes(notes)
        doc.core_properties.title = f"{self.pack.entity} — Financial Statements"
        doc.core_properties.author = ""
        doc.save(str(path))


def to_pdf(docx_path, out_dir):
    """Convert with LibreOffice (headless, private profile) for the page check."""
    from bh_read import soffice as _soffice
    soffice = _soffice()
    prof = (R.HERE / ".cache" / "lo_profile").resolve().as_uri()
    r = subprocess.run([soffice, f"-env:UserInstallation={prof}", "--headless", "--convert-to", "pdf",
                        "--outdir", str(out_dir), str(docx_path)], capture_output=True, text=True, timeout=600)
    out = Path(out_dir) / (Path(docx_path).stem + ".pdf")
    if not out.exists():
        raise RuntimeError("LibreOffice could not convert the Word file: " + (r.stderr.strip() or r.stdout.strip()))
    return out


def face_pages(pdf_path, pack):
    """-> ({key: (first page, pages used)}, total pages) in the converted Word PDF."""
    import pymupdf as fitz
    doc = fitz.open(pdf_path)
    texts = [" ".join(p.get_text().split()) for p in doc]
    n = len(doc); doc.close()
    faces = [s for s in pack.sections if s.key in ("bs", "pl", "cfs")]
    starts, at = [], 0
    for s in faces:
        title = " ".join(s.head_lines[-1].split()) if s.head_lines else s.title
        pg = next((i for i in range(at, n) if title in texts[i]), None)
        starts.append(pg)
        at = (pg + 1) if pg is not None else at
    notes_at = next((i for i in range(at, n) if "Notes forming part of the Financial Statements" in texts[i]), n)
    res = {}
    for k, s in enumerate(faces):
        if starts[k] is None:
            res[s.key] = (None, None); continue
        nxt = next((x for x in starts[k + 1:] if x is not None), notes_at)
        res[s.key] = (starts[k] + 1, nxt - starts[k])
    return res, n


def build_checked(pack, presets, path, draft=False, keep_pdf_dir=None):
    """Build the .docx, convert it, and tighten any statement that spills until each is one page.
    -> (face page info, total pages, notes list)"""
    idx = {k: PRESETS.index(v) for k, v in presets.items()}
    notes = []
    tmp = Path(keep_pdf_dir) if keep_pdf_dir else Path(tempfile.mkdtemp(prefix="bhdocx_"))
    tmp.mkdir(parents=True, exist_ok=True)
    for attempt in range(len(PRESETS) + 1):
        Builder(pack, {k: PRESETS[i] for k, i in idx.items()}, draft).build(path)
        pdf = to_pdf(path, tmp)
        info, total = face_pages(pdf, pack)
        spill = [k for k, (pg, used) in info.items() if used is not None and used != 1]
        if not spill:
            break
        moved = False
        for k in spill:
            if idx[k] < len(PRESETS) - 1:
                idx[k] += 1; moved = True
        if not moved:
            notes.append("Word: " + ", ".join(spill) + " still exceed one page at the 9 pt floor with the tightest spacing")
            break
    for k, i in idx.items():
        if PRESETS[i] != presets[k]:
            notes.append(f"Word: {k.upper()} uses {PRESETS[i][0]:g} pt / tighter spacing than the PDF ({presets[k][0]:g} pt) to stay on one page in Word")
    return info, total, notes, pdf
