#!/usr/bin/env python3
"""bhprint — financial statement printing pack from a Black Horse Schedule III utility workbook.

    bhprint.py <utility.xlsb> [--units rupees|thousands|lakhs] [--out DIR] [--draft] [--no-docx] [--pages]

Reads the utility's output sheets, checks the figures, and writes a self-contained HTML file, a
WeasyPrint PDF, a Word file, a validation summary and a source map.
"""
import argparse
import json
import re
import subprocess
import sys
import shutil
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

EXIT_OK, EXIT_CHECKS, EXIT_USAGE, EXIT_FIT, EXIT_ENGINE = 0, 1, 2, 3, 4


def slug(s):
    return re.sub(r"[^A-Za-z0-9]+", "_", s).strip("_")


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("workbook", nargs="?", help="the finalised utility workbook (.xlsb)")
    ap.add_argument("--units", choices=["rupees", "thousands", "lakhs"],
                    help="presentation of rupee amounts (default: exactly as the utility shows them)")
    ap.add_argument("--decimals", type=int, help="decimals for thousands / lakhs (default 2)")
    ap.add_argument("--out", default="bhprint_out", help="output folder (default ./bhprint_out)")
    ap.add_argument("--draft", action="store_true", help="produce the pack marked DRAFT even if a financial check fails")
    ap.add_argument("--no-docx", action="store_true", help="skip the Word file")
    ap.add_argument("--no-xlsx", action="store_true", help="skip the Excel statements workbook")
    ap.add_argument("--settings", help="print settings workbook (default: <entity>_print_settings.xlsx in the output folder)")
    ap.add_argument("--force", action="store_true", help="overwrite a Word file that was edited after the tool last wrote it")
    ap.add_argument("--keep-nil-rows", action="store_true",
                    help="print all-nil rows of wide schedules (fixed assets) instead of leaving them out")
    ap.add_argument("--pages", action="store_true", help="also render every PDF page to PNG (for the visual inspection)")
    ap.add_argument("--selftest", action="store_true", help="run the built-in self-check and exit")
    a = ap.parse_args(argv)
    RESULT.clear(); RESULT.update(exit=None, error=None, files={}, checks=[], notes=[])

    def stop(msg, code):
        RESULT.update(exit=code, error=msg)
        print(msg, file=sys.stderr)
        return code
    if a.selftest:
        import test_bhprint
        return test_bhprint.run()
    if not a.workbook:
        ap.error("workbook is required")
    try:
        import weasyprint  # noqa: F401
    except Exception as e:      # the PDF engine is fixed; never substituted
        return stop(f"WeasyPrint is not available in this interpreter ({e}). Nothing was produced; no other PDF engine is used.", EXIT_ENGINE)

    import bh_read, bh_model as M, bh_render as R, bh_check as C, bh_settings as S
    t0 = time.time()
    say = lambda *x: print(*x, flush=True)
    book, master, problem = open_utility(a.workbook)
    if problem:
        return stop("error: " + problem, EXIT_USAGE)
    pack = M.build_pack(book, master, keep_nil=a.keep_nil_rows)
    if not any(s.key == "bs" for s in pack.sections):
        return stop("error: the BS sheet has no printable rows", EXIT_USAGE)
    unscaled = M.mark_money(book, pack.sections)
    src_mode, src_cap = M.source_units(master, pack.sections)
    want = a.units or src_mode
    if src_mode != "rupees" and want != src_mode:
        return stop(f"error: this workbook is already rounded by the utility (Master 'Round off Amount in' = "
                    f"{master.get('round')!r}; statements say {src_cap!r}). Amounts are only ever scaled from full rupees, "
                    f"never un-rounded or re-rounded. Either run without --units to print it as it stands, or set the Master "
                    f"to 'In Rs', save, and run again with --units {want}.", EXIT_USAGE)
    M.render_values(pack.sections)                 # texts as the workbook shows them
    checks = C.run(book, pack, master, {'thousands': 1000, 'lakhs': 100000}.get(src_mode, 1))             # always on the source values, before any scaling
    pairs = list(C.PAIRS)
    fails = [c for c in checks if c.status == C.FAIL]
    RESULT.update(entity=pack.entity, checks=[dict(status=c.status, name=c.name, detail=c.detail, items=c.items) for c in checks])

    out = Path(a.out).expanduser(); out.mkdir(parents=True, exist_ok=True)
    # print settings: formatting choices only, read (or created) while the labels still read as in the workbook
    spath = Path(a.settings).expanduser() if a.settings else out / f"{slug(pack.entity)}_print_settings.xlsx"
    try:
        entries, lines, pk, srep = S.sync(spath, pack)
    except PermissionError:
        return stop(f"error: the print settings file is open in Excel and cannot be read or updated: {spath}. Close it and run again.", EXIT_USAGE)
    opts = S.pack_options(pk)
    R.set_layout(opts["margins"], opts["face_num"], opts["note_num"])

    scale, new_cap, dec = 1, None, None
    if src_mode == "rupees" and want != "rupees":
        scale, new_cap = M.UNIT_MODES[want]
        d = opts["dec"].get(want)
        dec = a.decimals if a.decimals is not None else (int(d) if d is not None else 2)
    units_label = {"rupees": "full rupees", "thousands": "rupees in thousands", "lakhs": "rupees in lakhs",
                   "other": "as rounded by the utility"}[want] + ("" if scale != 1 or src_mode == "rupees" else " (as rounded by the utility itself)")

    say(f"{pack.entity} — utility version {master.get('version') or 'unknown'}; source units: {src_cap or 'In Rs'}; printing in {units_label}")
    M.render_values(pack.sections, scale, dec, src_cap, new_cap)
    rdiffs = C.rounding_differences(book, pack, scale, dec)
    srep.update(S.apply(pack, entries, lines)); srep["path"] = str(spath)

    period = next((m.group(0) for s in pack.sections if s.key == "bs" for t in s.head_lines
                   for m in [C.DATE_RX.search(t)] if m), "period")
    draft = a.draft
    stem = f"{slug(pack.entity)}_{slug(period)}_{want}" + ("_DRAFT" if draft else "")
    RESULT.update(stem=stem, out=str(out), files={"settings": str(spath)})
    for c in checks:
        say(f"  [{c.status}] {c.name}: {c.detail}")
    extra = dict(settings=srep, xl=None, word_note=None)
    if fails and not draft:
        summ = out / f"{stem}_validation.md"
        summ.write_text(summary(pack, master, checks, rdiffs, None, None, None, units_label, a, book, unscaled, src_cap,
                                produced=False, extra=extra), encoding="utf-8")
        RESULT["files"]["validation"] = str(summ)
        return stop(f"\n{len(fails)} financial check(s) failed; no pack was produced. See {summ}\n"
                    f"Fix the workbook, or re-run with --draft to produce the pack marked DRAFT.", EXIT_CHECKS)

    try:
        presets = R.fit_faces(pack, draft, start=opts["start"])
    except R.FitError as e:
        return stop(f"\nSTOPPED: {e}", EXIT_FIT)
    h = R.Html(pack, presets, draft)
    html_text = h.document()
    (out / f"{stem}.html").write_text(html_text, encoding="utf-8")
    doc = R.render(html_text)
    pdf = out / f"{stem}.pdf"
    try:
        doc.write_pdf(str(pdf))
    except PermissionError:
        return stop(f"error: {pdf.name} is open in another program and cannot be replaced. Close it and run again.", EXIT_USAGE)
    RESULT["files"].update(pdf=str(pdf), html=str(out / f"{stem}.html"))
    pages = {k: (R.page_of(doc, k), R.page_of(doc, k + "-end")) for k in ("bs", "pl", "cfs") if any(s.key == k for s in pack.sections)}
    lay = C.pdf_layout(str(pdf), R.MARGIN, {p for p, _ in pages.values()})
    lay["face"] = pages
    lay["notes"] = (R.page_of(doc, "notes"), R.page_of(doc, "notes-end"))
    lay["split"] = h.split_notes; lay["overfull"] = h.overfull; lay["presets"] = presets
    lay["warnings"] = sorted(set(R.WARNINGS))
    txt = C.pdf_text_compare(str(pdf), pack)
    say(f"  PDF: {lay['pages']} pages; " + ", ".join(f"{k.upper()} p{p[0]}" for k, p in pages.items()))

    stamp_file = out / ".bhprint_runs.json"
    try:
        stamps = json.loads(stamp_file.read_text())
    except (OSError, ValueError):
        stamps = {}
    word = None
    if not a.no_docx:
        import bh_docx
        target, extra["word_note"] = docx_target(out, stem, stamps, a.force)
        if extra["word_note"]:
            say("  " + extra["word_note"])
        try:
            info, total, wnotes, wpdf = bh_docx.build_checked(pack, presets, target, draft, keep_pdf_dir=out / "word_check")
        except PermissionError:
            return stop(f"error: {target.name} is open in Word and cannot be replaced. Close it and run again.", EXIT_USAGE)
        stamps[target.name] = target.stat().st_mtime
        word = dict(info=info, pages=total, notes=wnotes, pdf=str(wpdf), file=target.name)
        RESULT["files"]["docx"] = str(target)
        say(f"  Word: {total} pages when converted by LibreOffice; " + ", ".join(f"{k.upper()} p{v[0]} ({v[1]} page)" for k, v in info.items()))
    if not a.no_xlsx:
        import bh_xlcheck
        xl = out / f"{stem}_statements.xlsx"
        try:
            st = bh_xlcheck.build(pack, book, xl, scale, dec, pairs, units_label, presets, draft)
        except PermissionError:
            return stop(f"error: {xl.name} is open in Excel and cannot be replaced. Close it and run again.", EXIT_USAGE)
        extra["xl"] = dict(bh_xlcheck.verify(xl, pack, st, scale, dec, keep_pdf_dir=out / "excel_check"), file=xl.name, sums=st["sums"],
                           links=st["links"], kept=st["kept_value"], checks=st["checks"])
        RESULT["files"]["xlsx"] = str(xl)
        x = extra["xl"]; cn = x["counts"]; xp = x["pdf"] or {}
        say(f"  Excel statements workbook: {cn.get('texts', 0)} text lines, {cn.get('figures', 0)} figures and {cn.get('notes', 0)} notes of the pack; "
            f"{len(x['missing'])} missing; {st['sums']} sum formulas, {st['links']} statement-to-note links, {st['checks']} tie-out rows; "
            f"recalculated: {len(x['errors'])} errors, {len(x['mismatches'])} figures differ from the print; prints on {xp.get('pages', '?')} pages, "
            + ", ".join(f"{k.upper()} p{v[0]} ({v[1]} page)" for k, v in (xp.get("face") or {}).items()))
    stamps["_last_run"] = time.time()
    stamp_file.write_text(json.dumps(stamps, indent=1))
    if a.pages:
        pd = out / "pages"; pd.mkdir(exist_ok=True)
        for f in pd.glob(f"{stem}-*.png"):
            f.unlink()
        subprocess.run([shutil.which("pdftoppm") or "pdftoppm", "-r", "110", "-png", str(pdf), str(pd / stem)], check=False)
    (out / f"{stem}_source_map.json").write_text(json.dumps(source_map(pack, book), indent=1, ensure_ascii=False), encoding="utf-8")
    extra["coverage"] = cv = C.source_coverage(book, pack, txt["missing"])
    say(f"  Source rows: {sum(a for a, _ in cv['sheets'].values())} rows with content inside the print areas; {cv['printed']} printed; "
        f"{sum(cv['reasons'].values())} left out for a stated reason; {len(cv['unexplained'])} unexplained")
    vpath = out / f"{stem}_validation.md"
    vpath.write_text(
        summary(pack, master, checks, rdiffs, lay, txt, word, units_label, a, book, unscaled, src_cap, produced=True, scale=scale, extra=extra),
        encoding="utf-8")
    RESULT["files"]["validation"] = str(vpath)
    RESULT.update(pages=lay["pages"], face_pages={k: v[0] for k, v in pages.items()}, notes_page=lay["notes"][0], draft=draft)
    say(f"  written to {out}/ as {stem}.* in {time.time() - t0:.0f}s")
    xl_bad = extra["xl"] and (extra["xl"]["errors"] or extra["xl"]["mismatches"] or extra["xl"]["missing"])
    bad_layout = lay["nprob"] or lay["overfull"] or txt["missing"] or cv["unexplained"] or any(p[0] != p[1] or p[0] is None for p in pages.values())
    if bad_layout or xl_bad:
        return stop("layout, text-comparison or Excel workbook problems were found; see the validation summary", EXIT_FIT)
    RESULT["exit"] = EXIT_OK
    return EXIT_OK


def docx_target(out, stem, stamps, force=False):
    """Where the Word file goes. A .docx changed since this tool last wrote it (or not written by
    it at all) holds someone's edits and is never overwritten silently: the fresh one gets _new."""
    target = Path(out) / f"{stem}.docx"
    if target.exists() and not force and target.stat().st_mtime > stamps.get(target.name, 0) + 2:
        new = Path(out) / f"{stem}_new.docx"
        return new, (f"{target.name} was edited after this tool last wrote it (or was not written by it), so it was left "
                     f"untouched; the fresh Word file is {new.name}. Use --force to overwrite.")
    return target, None


RESULT = {}        # what the last main() call did, for the staff front end (bh_ui.py)


def open_utility(path):
    """-> (book, master, None) or (None, None, sentence saying why the file cannot be used)."""
    import bh_read
    try:
        book = bh_read.load(path)
    except (FileNotFoundError, ValueError, RuntimeError) as e:
        return None, None, str(e)
    names = set(book.sheet_names)
    if {"BS(V)", "P&L(V)"} & names and "BS" not in names:
        return None, None, ("this is the non-corporate 'BS Automation Tool' (BS(V)/P&L(V)/Partners sheets). "
                            "Only the company utility (Sch 3 Automation Tool 1.1.x) is supported.")
    need = {"BS", "P&L"} - names
    if need or not ({"Master"} & names):
        return None, None, f"not a Black Horse Sch 3 utility workbook — missing sheet(s): {', '.join(sorted(need) or ['Master'])}"
    return book, bh_read.read_master(book), None


def inspect(path):
    """What the front end needs to know about a workbook before a run."""
    import bh_model as M
    book, master, problem = open_utility(path)
    if problem:
        return dict(error=problem)
    pack = M.build_pack(book, master)
    M.mark_money(book, pack.sections)
    mode, cap = M.source_units(master, pack.sections)
    return dict(entity=pack.entity, version=master.get("version"), units=mode, caption=cap or "(In Rs)",
                cfs=any(s.key == "cfs" for s in pack.sections))


def source_map(pack, book):
    out = {"workbook": book.path.name, "sections": []}
    for sec in pack.sections:
        s = {"section": sec.key, "sheet": sec.sheet, "title_lines": sec.head_lines, "blocks": []}
        for b in sec.blocks:
            if b.kind in ("heading", "para", "units"):
                s["blocks"].append({"type": b.kind, "text": b.text[:80], "cell": getattr(b, "src", None),
                                    **({"note": b.num} if b.kind == "heading" else {})})
            elif b.kind == "table":
                t = b.table
                rows = t.head + t.body
                if not rows:
                    continue
                first, last = rows[0].r, rows[-1].r
                from bh_read import col_letter
                tb = {"type": "table", "range": f"{sec.sheet}!{col_letter(t.starts[0])}{first}:{col_letter(t.starts[-1])}{last}", "rows": []}
                for row in t.body:
                    tb["rows"].append({"kind": row.kind, "label": row.label()[:70],
                                       "cells": {it.src: it.text for it in row.items if it.kind != "text"}})
                s["blocks"].append(tb)
        if sec.sign and sec.sign.body:
            rr = [r.r for r in sec.sign.body]
            s["signature_block"] = f"{sec.sheet}!rows {min(rr)}-{max(rr)}"
        out["sections"].append(s)
    return out


def summary(pack, master, checks, rdiffs, lay, txt, word, units_label, a, book, unscaled, src_cap, produced, scale=1, extra=None):
    import bh_check as C, bh_render as R, bh_model as M
    L = []
    w = L.append
    w(f"# Validation summary — {pack.entity}")
    w("")
    w(f"- Workbook: `{book.path.name}` (Sch 3 Automation Tool version {master.get('version') or 'not found on Master'})")
    w(f"- Presentation: {units_label}; the workbook itself shows {src_cap or '(In Rs)'}")
    fails = [c for c in checks if c.status == C.FAIL]
    if not produced:
        w(f"- **No pack produced**: {len(fails)} financial check(s) failed and `--draft` was not given.")
    elif a.draft:
        w("- Status: **DRAFT** — every page carries a DRAFT designation." + (f" {len(fails)} financial check(s) failed." if fails else " (requested with --draft; no financial check failed.)"))
    else:
        w("- Status: final print pack; no financial check failed.")
    w("")
    if lay:
        w("## Pages")
        w(f"- Total pages (WeasyPrint PDF, A4 portrait): **{lay['pages']}**; page sizes found (mm): {sorted(lay['sizes'])}")
        names = {"bs": "Balance sheet", "pl": "Statement of profit and loss", "cfs": "Cash flow statement"}
        for k, (p0, p1) in lay["face"].items():
            pt = lay["presets"][k][0]
            ok = p0 is not None and p0 == p1
            w(f"- {names[k]}: page **{p0}**" + (f" — exactly one page, {pt:g} pt" if ok else f" — RUNS TO PAGE {p1}"))
        if "cfs" not in lay["face"]:
            w("- Cash flow statement: not in the pack (see source limitations)")
        if lay["notes"][0]:
            w(f"- Notes and disclosures: pages {lay['notes'][0]} to {lay['notes'][1]}")
        w(f"- Text outside margins / overlapping words: {lay['nprob'] or 'none found'}")
        for p in lay["problems"][:15]:
            w(f"  - {p}")
        for p in lay["overfull"]:
            w(f"  - {p}")
        w(f"- Sparse pages: {'; '.join(lay['sparse']) or 'none'}")
        w(f"- WeasyPrint warnings: {len(lay.get('warnings', [])) or 'none'}")
        for m in lay.get("warnings", [])[:10]:
            w(f"  - {m[:200]}")
        for s in lay["split"]:
            w(f"- Wide table: {s}")
        w("")
    w("## Financial checks (on source values, before any units presentation)")
    w("")
    w("| Result | Check | Detail |")
    w("|---|---|---|")
    for c in checks:
        w(f"| {c.status} | {c.name} | {c.detail} |")
    w("")
    disc = [c for c in checks if c.items]
    if disc:
        w("## Discrepancies and items to review")
        for c in disc:
            w(f"\n**{c.name}** ({c.status})")
            for it in c.items:
                w(f"- {it}")
        w("")
    w("## Rounding differences")
    if rdiffs:
        w(f"{len(rdiffs)} printed total(s) differ from the sum of their printed components. Totals are the rounded source "
          "total and were not re-added:")
        w("")
        w("| Cell | Line | Printed total | Sum of printed components | Difference |")
        w("|---|---|---|---|---|")
        for ref, lab, tot, s, d in rdiffs[:200]:
            f2 = lambda x: M.fmt_amount(float(x), max(0, -x.as_tuple().exponent), True, dash=False)
            w(f"| {ref} | {lab[:50]} | {f2(tot)} | {f2(s)} | {f2(d)} |")
        if len(rdiffs) > 200:
            w(f"| … | {len(rdiffs) - 200} more | | | |")
    else:
        w("None: every printed total that is a plain sum equals the sum of its printed components.")
    w("")
    if scale != 1:
        w("## Figures left unscaled")
        w(f"{len(unscaled)} numeric cells were treated as counts, rates or per-share figures and printed as in the workbook:")
        seen = set()
        for ref, lab, raw in unscaled:
            key = (ref.split("!")[0], lab)
            if key in seen:
                continue
            seen.add(key)
            w(f"- {ref}: {lab[:70]}")
            if len(seen) >= 60:
                w("- …"); break
        w("")
    w("## Source limitations and choices")
    for key, name, why in pack.choices:
        w(f"- {key}: printed from `{name}` — {why}")
    for m in pack.missing:
        w(f"- {m}")
    for f in sorted(set(pack.fixes)):
        w(f"- Text repair: {f}")
    dz = [(s.sheet, s.dropped_blank_zero) for s in pack.sections if s.dropped_blank_zero]
    for sh, n in dz:
        w(f"- {sh}: {n} visible row(s) with no caption and only nil amounts were not printed")
    for sec in pack.sections:
        if getattr(sec, "pruned_nil", 0):
            w(f"- {sec.sheet}: {sec.pruned_nil} row(s) whose every amount is nil, in schedules of five or more amount columns, "
              "were not printed (use --keep-nil-rows to print them)")
    if getattr(pack, "cfs_nil", 0):
        w(f"- CFS: {pack.cfs_nil} line(s) nil in both periods were not printed, following the Master setting "
          f"'Face Printing' = {master.get('face_print')!r} (use --keep-nil-rows to print them)")
    for d in pack.duplicates:
        w(f"- Same schedule visible twice in the workbook, printed twice: {d}. Hide the copy that is not wanted.")
    if pack.empty_heads:
        w(f"- {len(pack.empty_heads)} heading(s) are visible in the workbook with nothing under them and print that way "
          "(hide them in the utility if they are not meant to appear): " + "; ".join(pack.empty_heads[:12])
          + (" …" if len(pack.empty_heads) > 12 else ""))
    w("- Hidden rows: a row prints only if the utility left it visible inside the sheet's print area; hidden rows that hold "
      "non-zero amounts are listed above, not printed.")
    w("")
    if txt:
        w("## Text extracted from the PDF against the model")
        w(f"- {txt['figures']} figures ({txt['distinct']} distinct) and {txt['captions']} captions/paragraphs compared")
        w(f"- Figures missing from the PDF text: {len(txt['missing']) or 'none'}")
        for m in txt["missing"][:20]:
            w(f"  - {m}")
        w(f"- Figures appearing more often than expected: {len(txt['extra']) or 'none'}")
        for m in txt["extra"][:20]:
            w(f"  - {m}")
        w(f"- Captions not found: {len(txt['captions_missing']) or 'none'}")
        for m in txt["captions_missing"][:20]:
            w(f"  - {m}")
        w("")
    if word:
        w("## Word file")
        w(f"- Converted with LibreOffice for checking: {word['pages']} pages")
        for k, (pg, used) in word["info"].items():
            w(f"- {k.upper()}: page {pg}, {'exactly one page' if used == 1 else f'{used} pages — NOT one page'}")
        for n in word["notes"]:
            w(f"- {n}")
        w("- The WeasyPrint PDF is the authoritative print output; the Word file is for editing.")
        w("")
    extra = extra or {}
    if word and extra.get("word_note"):
        w(f"- **Word file not overwritten**: {extra['word_note']}")
        w("")
    sr = extra.get("settings")
    if sr:
        w("## Print settings file")
        w(f"- `{Path(sr['path']).name}`: " + ("created on this run with the workbook's own layout" if sr.get("created") else "read and applied")
          + ". It holds formatting choices only; no figure is read from it.")
        w(f"- Applied: {sr.get('relabelled', 0)} edited label(s), {sr.get('hidden', 0)} hidden line(s)")
        if sr.get("hidden_amounts"):
            w(f"- **Hidden lines that carry an amount: {len(sr['hidden_amounts'])}** (the totals they belong to are unchanged and still include them)")
            for x in sr["hidden_amounts"]:
                w(f"  - {x}")
        if sr.get("new"):
            w(f"- Lines new in the workbook since the settings file was written ({len(sr['new'])}), added at their place with default formatting:")
            for x in sr["new"][:60]:
                w(f"  - {x}")
        if sr.get("lost"):
            w(f"- Lines in the settings file that the workbook no longer prints ({len(sr['lost'])}), removed from the file:")
            for x in sr["lost"][:60]:
                w(f"  - {x}")
        for x in sr.get("ignored", []):
            w(f"- Not applied: {x}")
        w("")
    cv = extra.get("coverage")
    if cv:
        w("## Nothing dropped unseen: the utility's rows against the pack")
        w(f"- Rows with text or an amount inside the print areas: {sum(a for a, _ in cv['sheets'].values())}; printed: {cv['printed']} ("
          + ", ".join(f"{k} {b} of {a}" for k, (a, b) in cv["sheets"].items()) + ").")
        w(f"- Every printed line is also looked for in the PDF's text: {cv['pdf_missing']} not found.")
        w("- Rows deliberately not printed, by reason:")
        for k, v in cv["reasons"].most_common():
            w(f"  - {v}: {k}")
        if cv.get("listed"):
            w("- The visible rows among them that carry text:")
            for x in cv["listed"][:150]:
                w(f"  - {x}")
        w(f"- Rows left out with no stated reason: {len(cv['unexplained'])}" + (" (this is a fault: tell whoever maintains the tool)" if cv["unexplained"] else ""))
        for x in cv["unexplained"][:60]:
            w(f"  - {x}")
        w("")
    xl = extra.get("xl")
    if xl:
        w("## Excel statements workbook")
        cn, xp = xl["counts"], xl["pdf"] or {}
        w(f"- `{xl['file']}`: the whole pack as printable sheets (BS, P&L, CFS, Notes) in the PDF's order and layout, A4 portrait, "
          f"each statement fitted to one page, notes one page wide with page breaks placed and table headers repeated after a break.")
        if cn:
            w(f"- Completeness, read back from the file: {cn['texts']} text lines and {cn['figures']} figures of the pack looked for, "
              f"{cn['texts_missing']} text(s) and {cn['figures_missing']} figure(s) missing; {cn['notes_found']} of {cn['notes']} numbered notes present.")
        w(f"- Formulas: {xl['sums']} totals written as sums of their printed lines, {xl['links']} statement figures linked to their note, "
          f"{xl['checks']} tie-out formulas on the Checks sheet; {xl['kept']} totals kept as values because a component is not a printed line.")
        w(f"- Recalculated through LibreOffice and read back: {xl['n_formulas']} formula cells, {len(xl['errors'])} error(s); "
          f"every figure compared with the printed one, {len(xl['mismatches'])} differ; "
          f"{xl['diffs']} tie-out row(s) show DIFFERENCE (the same breaks as in the checks above).")
        if xp:
            w(f"- Printed through LibreOffice: {xp['pages']} pages; " + ", ".join(f"{k.upper()} on page {v[0]} ({v[1]} page)" for k, v in xp["face"].items())
              + f"; cells printing as ####: {xp['hashes']}; figures not legible in the print: {len(xp['print_missing'])}."
              " Excel itself can paginate the notes slightly differently; the page breaks are explicit and the sheets are set to fit the page width.")
        for x in (xl["errors"] + xl["mismatches"] + xl["missing"])[:40]:
            w(f"  - {x}")
        w("- For review and printing. Figures are changed only in the utility; the signed version is the PDF.")
        w("")
    w("## Method")
    w("- PDF engine: WeasyPrint, from the HTML file in this folder; font Carlito (embedded).")
    w("- Visual inspection of every page: **not something this tool can do**. Run with `--pages` and look at each PNG "
      "before the pack goes out.")
    return "\n".join(L) + "\n"


if __name__ == "__main__":
    sys.exit(main())
