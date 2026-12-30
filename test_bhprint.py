"""Self-check: number formatting, rounding with the totals rule, and the one-page fit ladder.
Run: python bhprint.py --selftest   (or: python test_bhprint.py). Synthetic data only."""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import bh_model as M
import bh_read
import bh_check as C

FMT = '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)'


def sheet(rows, name="BS"):
    """rows: list of (label, value-or-formula, bold) -> a tiny statement sheet with a signature block."""
    sh = bh_read.Sheet(name)

    def put(r, c, v, bold=False, fmt="General", formula=None, align=None):
        cell = bh_read.Cell(); cell.v = v; cell.bold = bold; cell.fmt = fmt; cell.formula = formula; cell.align = align
        sh.cells[(r, c)] = cell
    put(1, 2, "TEST COMPANY PRIVATE LIMITED", True)
    put(2, 2, "Balance Sheet as at 31-March-2026", True)
    put(3, 4, "(In Rs)")
    put(4, 2, "Particulars", True); put(4, 3, "Note", True); put(4, 4, "As at\n31-March-2026", True)
    r = 5
    for label, val, bold in rows:
        put(r, 2, label, bold)
        if val is not None:
            f = val if isinstance(val, str) else None
            put(r, 4, None if f else val, bold, FMT, f)
        r += 1
    put(r + 1, 2, "As per our report of even date")
    put(r + 2, 2, "For TEST & CO", True); put(r + 2, 4, "For and on behalf of the Board", True)
    put(r + 4, 2, "Partner"); put(r + 4, 4, "Director")
    sh.area = (2, 1, 4, r + 4)
    sh.widths = {2: 50, 3: 6, 4: 16}
    return sh


def run():
    # --- number formatting
    assert M.indian_group("123456789") == "12,34,56,789"
    assert M.fmt_amount(123456789) == "12,34,56,789"
    assert M.fmt_amount(-1234567.891, 2) == "(12,34,567.89)"
    assert M.fmt_amount(0) == "–"                      # true nil
    assert M.fmt_amount(0.32) == "0"                   # rounds to zero but is not nil
    assert M.fmt_amount(None) == ""                    # blank stays blank
    assert M.fmt_amount(999.5) == "1,000" and M.fmt_amount(2.675, 2) == "2.68" and M.fmt_amount(-0.5) == "(1)"
    assert M.fmt_info(FMT) == ("num", 0, True) and M.fmt_info("0.00%") == ("pct", 2, False)
    assert M.fmt_info("dd-mmm-yy")[0] == "date" and M.fmt_info("General")[0] == "general"
    assert M.parse_sum("=SUM(D5:D7)") == [(1, 5, 4), (1, 6, 4), (1, 7, 4)]
    assert M.parse_sum("=+D5-D6") == [(1, 5, 4), (-1, 6, 4)] and M.parse_sum("=(BE11+BA11)/$V$2") is None

    # --- rounding with the totals rule: three items of 1,49,000 and a total of 4,47,000
    rows = [("Item A", 149000, False), ("Item B", 149000, False), ("Item C", 149000, False), ("Total", "=SUM(D5:D7)", True)]
    sh = sheet(rows)
    sh.cells[(8, 4)].v = 447000
    book = bh_read.Book(); book.sheets["BS"] = sh; book.path = Path("synthetic.xlsb")
    sec = M.extract(sh, "bs", "BS", faces=True)
    for b in sec.blocks:
        if b.kind == "table":
            for row in b.table.body:
                for it in row.items:
                    if it.kind == "num":
                        it.money = True
    M.render_values([sec], 100000, 2, "(In Rs)", "(Rs in lakhs)")
    t = next(b.table for b in sec.blocks if b.kind == "table")
    figs = [it.text for row in t.body for it in row.items if it.kind == "num"]
    assert figs == ["1.49", "1.49", "1.49", "4.47"], figs        # total is round(4,47,000), not 1.49 x 3 = 4.47 (agrees here)
    pack = M.Pack(); pack.sections = [sec]; pack.entity = "TEST COMPANY PRIVATE LIMITED"
    assert C.rounding_differences(book, pack, 100000, 2) == []
    # make the components 1,49,600 each: each prints 1.50, the total 4,48,800 prints 4.49, never 4.50
    for r in (5, 6, 7):
        sh.cells[(r, 4)].v = 149600
    sh.cells[(8, 4)].v = 448800
    sec = M.extract(sh, "bs", "BS", faces=True)
    for b in sec.blocks:
        if b.kind == "table":
            for row in b.table.body:
                for it in row.items:
                    if it.kind == "num":
                        it.money = True
    M.render_values([sec], 100000, 2, "(In Rs)", "(Rs in lakhs)")
    t = next(b.table for b in sec.blocks if b.kind == "table")
    figs = [it.text for row in t.body for it in row.items if it.kind == "num"]
    assert figs == ["1.50", "1.50", "1.50", "4.49"], figs
    pack.sections = [sec]
    rd = C.rounding_differences(book, pack, 100000, 2)
    assert len(rd) == 1 and str(rd[0][4]) == "-0.01", rd         # listed, with the amount
    assert sec.units == "(Rs in lakhs)"
    assert any(b.kind == "units" and b.text == "(Rs in lakhs)" for b in sec.blocks)

    # --- tie-outs are measured in rupees; the ageing schedule must agree with its note and the balance sheet
    assert C.agree(100, 100.4) == "same" and C.agree(100, 104) == "rounding" and C.agree(100, 106) == "diff"
    assert C.date_key("Trade Receivables ageing schedule as at 31-March-2026") == (31, "mar", 26)
    assert C.date_key("As at\n31 March 2025") == (31, "mar", 25) and C.date_key("Particulars") is None

    def v(raw, ci, src, kind="num"):
        x = M.V(); x.raw = raw; x.kind = kind; x.dec = 0; x.ci = ci; x.src = src; x.text = str(raw); x.span = 1
        x.bold = False; x.formula = None
        return x

    def tab(head, body):
        t = M.Table(); t.head = [M.Row(1, [v(h, i, f"N!h{i}", "text") for i, h in enumerate(hr)]) for hr in head]
        t.body = [M.Row(10 + i, [v(c, j, f"N!{'ABC'[j]}{10 + i}", "text" if isinstance(c, str) else "num") for j, c in enumerate(r)])
                  for i, r in enumerate(body)]
        t.colkind = ["label"] + ["num"] * (len(head[-1]) - 1)
        return t
    keys = ((31, "mar", 26), (31, "mar", 25))
    main_t = tab([["Particulars", "31-March-2026", "31-March-2025"]], [["Unsecured", 100, 80], ["Total", 100, 80]])
    age = tab([["Particulars", "Less than 6 months", "Total"]], [["Undisputed", 90, 90], ["Total", 90, 90]])
    idx = {"12": {"title": "Trade Receivables", "main": [main_t], "all": [main_t, age], "sub": True,
                  "caps": ["Trade Receivables", "Trade Receivables ageing schedule as at 31-March-2026"]}}
    L = {"bs": [dict(label="(b) Trade Receivables", note="12", cy=v(100, 2, "BS!D9"), py=v(80, 3, "BS!E9"), kind="line", row=None)]}
    bad = C.ageing_checks(L, idx, keys)
    assert bad.status == C.FAIL and "difference (10)" in bad.items[0], (bad.status, bad.items)
    age.body[0].items[1].raw = age.body[0].items[2].raw = age.body[1].items[1].raw = age.body[1].items[2].raw = 100
    assert C.ageing_checks(L, idx, keys).status == C.PASS
    fv = C.face_vs_notes(L, idx, keys)
    assert fv.status == C.PASS, (fv.status, fv.items)
    L["bs"][0]["py"].raw = 60                     # previous period no longer agrees with the note: caught, with both cells
    fv = C.face_vs_notes(L, idx, keys)
    assert fv.status == C.FAIL and "BS!E9" in fv.items[0] and "N!C1" in fv.items[0], fv.items

    # --- print settings file: formatting only, keyed by source cell; figures cannot change through it
    import tempfile, time as _time
    import openpyxl
    import bh_settings as S
    import bhprint
    with tempfile.TemporaryDirectory() as td:
        sp = Path(td) / "settings.xlsx"
        sec = M.extract(sh, "bs", "BS", faces=True); M.render_values([sec]); pack.sections = [sec]
        entries, lines, pk, rep = S.sync(sp, pack)
        assert rep["created"] and sp.exists() and not lines
        wb = openpyxl.load_workbook(sp); ws = wb["Lines"]
        rows = {ws.cell(r, 1).value: r for r in range(2, ws.max_row + 1)}
        assert {"BS!5", "BS!6", "BS!7", "BS!8"} <= set(rows) and "Amount" not in [c.value for c in ws[1]]
        ws.cell(rows["BS!5"], 5, "Renamed item"); ws.cell(rows["BS!6"], 6, "No"); ws.cell(rows["BS!7"], 10, "Yes")
        ws.cell(rows["BS!5"], 8, 35)                               # move Item A after Item C (position 30)
        wb.save(sp)
        entries, lines, pk, rep = S.sync(sp, pack)
        assert not rep["created"] and not rep["new"] and not rep["lost"]
        ar = S.apply(pack, entries, lines)
        t = next(b.table for b in sec.blocks if b.kind == "table")
        got = [(row.label(), [it.text for it in row.items if it.kind == "num"]) for row in t.body]
        assert got == [("Item C", ["1,49,600"]), ("Renamed item", ["1,49,600"]), ("Total", ["4,48,800"])], got
        assert len(ar["hidden_amounts"]) == 1 and "BS!D6" in ar["hidden_amounts"][0]      # hidden amount is reported
        assert all(it.bold for it in t.body[0].items)             # Item C set bold
        assert t.body[1].items[-1].src == "BS!D5"                # the renamed line still shows the figure of its own cell
        # the workbook gains a line and loses one: edits kept, both lists reported, file rewritten
        sh2 = sheet([("Item A", 149600, False), ("Item C", 149600, False), ("Item D", 5, False), ("Total", 299205, True)])
        sh2.cells[(6, 2)].v = "Item C"
        sec2 = M.extract(sh2, "bs", "BS", faces=True); M.render_values([sec2]); p2 = M.Pack(); p2.sections = [sec2]; p2.entity = "T"
        entries, lines, pk, rep = S.sync(sp, p2)
        assert rep["new"] == [] and rep["lost"] == [], rep          # same source rows 5..8: nothing gained or lost
        sh3 = sheet([("Item A", 1, False), ("Total", 1, True)])
        sec3 = M.extract(sh3, "bs", "BS", faces=True); M.render_values([sec3]); p3 = M.Pack(); p3.sections = [sec3]; p3.entity = "T"
        entries, lines, pk, rep = S.sync(sp, p3)
        assert any(x.startswith("BS!7 ") for x in rep["lost"]) and any(x.startswith("BS!8 ") for x in rep["lost"]), rep
        l2, _ = S.read(sp)
        assert l2["BS!5"]["label"] == "Renamed item" and "BS!8" not in l2          # edit kept, lost lines dropped
        sh4 = sheet([("Item A", 1, False), ("Item New", 2, False), ("Total", 3, True)])
        sec4 = M.extract(sh4, "bs", "BS", faces=True); M.render_values([sec4]); p4 = M.Pack(); p4.sections = [sec4]; p4.entity = "T"
        entries, lines, pk, rep = S.sync(sp, p4)
        assert any("BS!7" in x for x in rep["new"]), rep
        assert S.pack_options({"Margin left (mm)": 20, "Statement type size step": "Auto", "Decimals, lakhs": 3}) == dict(
            start=0, margins={"left": 20.0}, face_num=None, note_num=None, dec={"thousands": None, "lakhs": 3.0})

        # --- Word overwrite guard: a .docx edited after the tool's last run is never overwritten
        out = Path(td); d = out / "X.docx"
        assert bhprint.docx_target(out, "X", {}) == (d, None)
        d.write_bytes(b"x"); stamps = {"X.docx": d.stat().st_mtime}
        assert bhprint.docx_target(out, "X", stamps)[0] == d                       # untouched since the tool wrote it
        import os
        os.utime(d, (_time.time() + 60, _time.time() + 60))                        # edited later
        tgt, note = bhprint.docx_target(out, "X", stamps)
        assert tgt.name == "X_new.docx" and "left untouched" in note
        assert bhprint.docx_target(out, "X", stamps, force=True) == (d, None)
        assert bhprint.docx_target(out, "X", {})[0].name == "X_new.docx"           # a file the tool never wrote

        # --- Excel statements workbook: complete, printable, totals as formulas, recalculated, same figures
        import bh_xlcheck
        sec = M.extract(sh, "bs", "BS", faces=True); M.render_values([sec]); pack.sections = [sec]
        sec.head_lines = ["TEST COMPANY PRIVATE LIMITED", "Balance Sheet as at 31-March-2026"]
        xl = out / "TEST_statements.xlsx"
        st = bh_xlcheck.build(pack, book, xl, 1, None, [dict(label="t", a=["BS!D8"], b=["BS!D8"], unit=1, kind="tie")], "full rupees")
        wbx = openpyxl.load_workbook(xl)
        assert st["sums"] == 1 and wbx.sheetnames[:2] == ["Read me", "BS"] and "for review and printing" in wbx["Read me"]["A2"].value
        ws = wbx["BS"]
        assert any(isinstance(c.value, str) and c.value.startswith("=ROUND(") for r in ws.iter_rows() for c in r)
        assert ws.page_setup.orientation == "portrait" and ws.page_setup.fitToWidth == 1 and ws.page_setup.fitToHeight == 1 and ws.print_area
        assert ws.sheet_view.showGridLines is False and "Page &P of &N" in ws.oddFooter.right.text
        assert bh_xlcheck.numfmt("12,34,567", 0).startswith("##\\,##\\,##0;(") and bh_xlcheck.numfmt("5", 2) == '0.00;(0.00);"–"'
        try:
            vr = bh_xlcheck.verify(xl, pack, st)
            assert not vr["errors"] and not vr["mismatches"] and not vr["missing"] and vr["n_faces"] == 4, vr
            assert vr["pdf"]["face"]["bs"][1] == 1 and vr["counts"]["figures"] == 4 and vr["counts"]["texts_missing"] == 0, vr
            sec.blocks[-1].table.body[0].items[0].text = "A line that is not in the workbook"     # completeness must notice
            assert bh_xlcheck.verify(xl, pack, st)["missing"]
        except RuntimeError as e:
            print(f"selftest: statements-workbook recalculation skipped ({e})")

    # --- one-page fit: a short statement fits at the first preset; an impossible one stops with the message
    try:
        import bh_render as R
    except Exception as e:
        print(f"selftest: formatting and rounding passed; fit check skipped (WeasyPrint not importable: {e})")
        return 1
    sec.head_lines = ["TEST COMPANY PRIVATE LIMITED", "Balance Sheet as at 31-March-2026"]
    chosen = R.fit_faces(pack)
    assert chosen["bs"] == R.PRESETS[0], chosen
    doc = R.render(R.Html(pack, chosen).document())
    assert len(doc.pages) == 1 and R.page_of(doc, "bs") == 1 and R.page_of(doc, "bs-end") == 1
    long_rows = [(f"Line item number {i}", 1000 + i, False) for i in range(46)]
    sec2 = M.extract(sheet(long_rows), "bs", "BS", faces=True)
    M.render_values([sec2])
    sec2.head_lines = ["TEST COMPANY PRIVATE LIMITED", "Balance Sheet"]
    p2 = M.Pack(); p2.sections = [sec2]; p2.entity = "TEST"
    mid = R.fit_faces(p2)["bs"]
    assert mid != R.PRESETS[0] and mid[0] >= R.FLOOR_PT, mid      # stepped down the ladder, never below 9 pt
    huge = [(f"Line item number {i}", 1000 + i, False) for i in range(160)]
    sec3 = M.extract(sheet(huge), "bs", "BS", faces=True)
    M.render_values([sec3]); sec3.head_lines = ["TEST", "Balance Sheet"]
    p3 = M.Pack(); p3.sections = [sec3]; p3.entity = "TEST"
    try:
        R.fit_faces(p3)
        raise AssertionError("160 rows cannot fit on one page at 9 pt")
    except R.FitError as e:
        assert "cannot fit legibly on one A4 portrait page" in str(e)
    print("selftest: all checks passed (formatting, rounding totals rule, tie-outs and ageing, print settings, overwrite guard, Excel statements workbook, one-page fit ladder)")
    return 0


def test_all():
    assert run() == 0


if __name__ == "__main__":
    sys.exit(run())
