"""Print settings workbook: formatting choices per printable line and for the pack.

The file holds no amounts and the tool reads no amounts from it: a line is identified by the
source cell it comes from (column Key), so an edited label, order or style can never change which
cell feeds a line or what figure it shows."""
import re
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.datavalidation import DataValidation

COLS = ["Key (do not edit)", "Where", "Type", "Label in workbook", "Label as printed", "Show", "Position",
        "Order", "Indent", "Bold", "Page break before"]
PACK = [  # (name, default, help)
    ("Statement type size step", "Auto", "Auto, or 1 (largest) to 11 (smallest). A statement that does not fit one page at the step still moves to the next."),
    ("Margin top (mm)", 14, ""), ("Margin bottom (mm)", 16, ""), ("Margin left (mm)", 14, ""), ("Margin right (mm)", 14, ""),
    ("Amount column width, statements (mm)", "Auto", "Auto = 25 mm or the widest figure"),
    ("Amount column width, notes (mm)", "Auto", "Auto = by number of columns"),
    ("Decimals, thousands", 2, "used when printing with --units thousands"),
    ("Decimals, lakhs", 2, "used when printing with --units lakhs"),
]
README = [
    "Print settings for the Black Horse print pack.",
    "Formatting only. Figures cannot be changed here: change them in the utility workbook and run the tool again.",
    "Sheet 'Lines': one row for every printed line. Edit only the columns from 'Label as printed' rightwards.",
    "  Label as printed - the wording to print. The line still shows the figure of the same source cell.",
    "  Show - No hides the line. Totals do not change; a hidden line with an amount is listed in the validation summary.",
    "  Order - leave blank to keep the workbook order. To move a line within its own table, type a number; lines sort by it, "
    "blank lines keep their Position number (10, 20, 30 ...). Headings and paragraphs are not moved.",
    "  Indent - indent level of the label (0, 1, 2 ...).   Bold - Yes / No.",
    "  Page break before - Yes starts a new page at that line (notes only; the three statements stay on one page each).",
    "  Signature lines are listed per cell: the text can be edited or hidden.",
    "Sheet 'Pack': type size, margins, amount column widths, decimals.",
    "When the workbook gains or loses lines, the tool keeps your edits, adds the new lines in their place and reports both lists.",
]


def _yes(v, default=True):
    if v is None or str(v).strip() == "":
        return default
    return str(v).strip().lower() in ("yes", "y", "true", "1")


def collect(pack):
    """Every printable line of the pack in print order: dicts with the key, the workbook label,
    defaults, and the model object. Call while the labels still read as in the workbook."""
    out = []
    for sec in pack.sections:
        where = {"bs": "Balance Sheet", "pl": "Profit and Loss", "cfs": "Cash Flow"}.get(sec.key, sec.sheet)
        note = ""
        for b in sec.blocks:
            if b.kind == "heading":
                if b.level == 1 and b.num:
                    note = f"Note {b.num}"
                out.append(dict(key=f"{sec.sheet}!{b.r}", where=f"{where} {note}".strip(), type="heading", label=b.text,
                                indent=0, bold=True, obj=b, sec=sec, table=None))
            elif b.kind == "para":
                out.append(dict(key=f"{sec.sheet}!{b.r}", where=f"{where} {note}".strip(), type="paragraph", label=b.text,
                                indent=0, bold=bool(b.bold), obj=b, sec=sec, table=None))
            elif b.kind == "table":
                for row in b.table.body:
                    lab = next((it for it in row.items if it.kind == "text"), None)
                    out.append(dict(key=f"{sec.sheet}!{row.r}", where=f"{where} {note}".strip(), type="total" if row.kind == "total" else "line",
                                    label=lab.text if lab is not None else "", indent=int(lab.indent or 0) if lab is not None else 0,
                                    bold=bool(row.kind in ("total", "caption") or (lab is not None and lab.bold)), obj=row, sec=sec, table=b.table))
        if sec.sign:
            for row in sec.sign.body:
                for it in row.items:
                    out.append(dict(key=it.src, where=f"{where} signature", type="signature", label=it.text, indent=0,
                                    bold=bool(it.bold), obj=it, sec=sec, table=sec.sign, row=row))
    pos = {}
    for e in out:                       # position inside its own table (or section for blocks)
        k = id(e["table"]) if e["table"] is not None else id(e["sec"])
        pos[k] = pos.get(k, 0) + 10
        e["pos"] = pos[k]
    return out


def read(path):
    """-> ({key: row dict}, {pack option: value}) or (None, {}) when there is no file."""
    path = Path(path)
    if not path.exists():
        return None, {}
    wb = openpyxl.load_workbook(path, data_only=True)
    lines, pk = {}, {}
    if "Lines" in wb.sheetnames:
        ws = wb["Lines"]
        head = [str(c.value or "").strip() for c in ws[1]]
        ix = {name: head.index(name) for name in COLS if name in head}
        for r in ws.iter_rows(min_row=2, values_only=True):
            g = lambda name: r[ix[name]] if name in ix and ix[name] < len(r) else None
            key = g(COLS[0])
            if key:
                lines[str(key).strip()] = dict(wb_label=g("Label in workbook") or "", label=g("Label as printed"),
                                               show=_yes(g("Show")), order=g("Order"), indent=g("Indent"),
                                               bold=g("Bold"), brk=_yes(g("Page break before"), False))
    if "Pack" in wb.sheetnames:
        for r in wb["Pack"].iter_rows(min_row=2, values_only=True):
            if r and r[0]:
                pk[str(r[0]).strip()] = r[1] if len(r) > 1 else None
    return lines, pk


def write(path, entries, old=None, pack_opts=None):
    """(Re)write the settings file from the current lines, carrying over the user's row for every
    line that still exists."""
    old = old or {}
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "Read me"
    for i, line in enumerate(README, 1):
        ws.cell(i, 1, line).font = Font(bold=i <= 2)
    ws.column_dimensions["A"].width = 130
    ws = wb.create_sheet("Lines")
    grey = PatternFill("solid", fgColor="E7E6E6")
    for j, name in enumerate(COLS, 1):
        c = ws.cell(1, j, name); c.font = Font(bold=True); c.fill = grey
    for i, e in enumerate(entries, 2):
        o = old.get(e["key"])
        edited = o is not None and o.get("label") is not None and str(o["label"]) != str(o.get("wb_label") or "")
        vals = [e["key"], e["where"], e["type"], e["label"], o["label"] if edited else e["label"],
                "Yes" if (o is None or o["show"]) else "No", e["pos"], o.get("order") if o else None,
                o["indent"] if o and o.get("indent") is not None else e["indent"],
                ("Yes" if _yes(o["bold"], e["bold"]) else "No") if o else ("Yes" if e["bold"] else "No"),
                "Yes" if (o and o["brk"]) else "No"]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j <= 4 or j == 7:
                c.fill = grey
            if j in (4, 5):
                c.alignment = Alignment(wrap_text=False)
    for col, w in zip("ABCDEFGHIJK", (16, 24, 11, 50, 50, 7, 9, 7, 7, 7, 12)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "E2"
    n = len(entries) + 1
    dv = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
    ws.add_data_validation(dv)
    for col in "FJK":
        dv.add(f"{col}2:{col}{max(n, 2)}")
    ws = wb.create_sheet("Pack")
    for j, name in enumerate(("Option", "Value", "Notes"), 1):
        c = ws.cell(1, j, name); c.font = Font(bold=True); c.fill = grey
    for i, (name, default, note) in enumerate(PACK, 2):
        v = (pack_opts or {}).get(name)
        ws.cell(i, 1, name).fill = grey; ws.cell(i, 2, default if v in (None, "") else v); ws.cell(i, 3, note)
    ws.column_dimensions["A"].width = 40; ws.column_dimensions["B"].width = 12; ws.column_dimensions["C"].width = 100
    wb.save(path)


def _num(v, lo, hi):
    try:
        x = float(v)
    except (TypeError, ValueError):
        return None
    return x if lo <= x <= hi else None


def pack_options(pk):
    """Validated pack options -> dict(start, margins, face_num, note_num, dec) with None for Auto / invalid."""
    step = _num(pk.get("Statement type size step"), 1, 11)
    m = {k: _num(pk.get(f"Margin {k} (mm)"), 5, 40) for k in ("top", "bottom", "left", "right")}
    return dict(start=int(step) - 1 if step else 0, margins={k: v for k, v in m.items() if v is not None},
                face_num=_num(pk.get("Amount column width, statements (mm)"), 12, 60),
                note_num=_num(pk.get("Amount column width, notes (mm)"), 10, 60),
                dec={"thousands": _num(pk.get("Decimals, thousands"), 0, 3), "lakhs": _num(pk.get("Decimals, lakhs"), 0, 4)})


def apply(pack, entries, lines):
    """Apply the user's rows to the model. -> report dict: hidden lines that carry an amount, and
    settings that were not applied. Figures are never touched: only labels, order, style, presence."""
    rep = dict(hidden_amounts=[], hidden=0, relabelled=0, ignored=[])
    drop_rows, drop_blocks, order = set(), set(), {}
    for e in entries:
        o = lines.get(e["key"])
        if o is None:
            continue
        obj, typ = e["obj"], e["type"]
        if o.get("label") is not None and str(o["label"]) != str(o.get("wb_label") or "") and str(o["label"]) != e["label"]:
            new = str(o["label"]); rep["relabelled"] += 1
            if typ in ("heading", "paragraph"):
                obj.text = new
            elif typ == "signature":
                obj.text = new
            else:
                lab = next((it for it in obj.items if it.kind == "text"), None)
                if lab is not None:
                    lab.text = new
                else:
                    rep["ignored"].append(f"{e['key']}: the line has no caption to relabel")
        bold = _yes(o.get("bold"), e["bold"])
        if bold != e["bold"]:
            if typ == "heading":
                rep["ignored"].append(f"{e['key']}: headings stay bold")
            elif typ in ("paragraph", "signature"):
                obj.bold = bold
            else:
                for it in obj.items:
                    it.bold = bold
                if not bold and obj.kind == "caption":
                    obj.kind = "plain"
        ind = _num(o.get("indent"), 0, 14)
        if ind is not None and int(ind) != e["indent"] and typ in ("line", "total"):
            lab = next((it for it in obj.items if it.kind == "text"), None)
            if lab is not None:
                lab.indent = int(ind)
        if o.get("brk"):
            if e["sec"].key in ("bs", "pl", "cfs") or typ == "signature":
                rep["ignored"].append(f"{e['key']}: page break not applied (each statement stays on one page)")
            else:
                obj.brk = True
        if o.get("order") not in (None, ""):
            x = _num(o["order"], -1e9, 1e9)
            if x is None or typ not in ("line", "total"):
                rep["ignored"].append(f"{e['key']}: order applies to lines inside a table only")
            else:
                order[id(obj)] = x
        if not o["show"]:
            rep["hidden"] += 1
            if typ in ("heading", "paragraph"):
                drop_blocks.add(id(obj))
            elif typ == "signature":
                e["row"].items.remove(obj)
            else:
                drop_rows.add(id(obj))
                amts = [it for it in obj.items if it.kind == "num" and isinstance(it.raw, (int, float)) and abs(it.raw) >= 0.005]
                if amts:
                    rep["hidden_amounts"].append(f"{e['key']} '{e['label']}': " + ", ".join(f"{it.src} = {it.text}" for it in amts))
    pos = {id(e["obj"]): e["pos"] for e in entries}
    for sec in pack.sections:
        sec.blocks = [b for b in sec.blocks if id(b) not in drop_blocks]
        for b in sec.blocks:
            if b.kind == "table":
                t = b.table
                t.body = [r for r in t.body if id(r) not in drop_rows]
                if any(id(r) in order for r in t.body):
                    t.body.sort(key=lambda r: order.get(id(r), pos.get(id(r), 0)))
    return rep


def sync(path, pack):
    """Read (or create) the settings file for this pack. -> (entries, lines, pack options, report).
    The file is rewritten only when it is new or the workbook's lines have changed."""
    entries = collect(pack)
    lines, pk = read(path)
    rep = dict(created=lines is None, new=[], lost=[])
    if lines is None:
        write(path, entries); lines = {}
    else:
        keys = {e["key"] for e in entries}
        rep["new"] = [f"{e['key']} '{e['label']}'" for e in entries if e["key"] not in lines]
        rep["lost"] = [f"{k} '{v.get('wb_label') or ''}'" for k, v in lines.items() if k not in keys]
        if rep["new"] or rep["lost"]:
            write(path, entries, lines, pk)
    return entries, lines, pk, rep
