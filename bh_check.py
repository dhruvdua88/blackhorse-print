"""Financial checks on source values, rounding differences, and checks on the produced PDF."""
import re
from collections import Counter

from bh_model import parse_sum, shown, clean, TOTAL_RE, quant

PASS, FAIL, WARN, INFO, NOTDONE = "PASS", "FAIL", "WARN", "INFO", "NOT PERFORMED"


class Check:
    def __init__(self, name, status, detail="", items=None):
        self.name = name; self.status = status; self.detail = detail; self.items = items or []


def _num(v):
    return v is not None and v.kind != "text" and isinstance(v.raw, (int, float))


SRC_SCALE = 1      # 1 for a full-rupee workbook, 1000 / 100000 when the utility itself rounded it
PAIRS = []         # every tie-out made by the last run(): dict(label, a=[cells], b=[cells], unit, kind)


def pair(label, a, b, unit=0, kind="tie"):
    PAIRS.append(dict(label=label, a=list(a), b=list(b), unit=max(unit, 1.0 / SRC_SCALE), kind=kind))


def unit_of(v):
    """Precision a cell's stored value can be compared at: one rupee, or the cell's displayed
    unit when the stored value is itself rounded to it (the utility rounds some cells of a
    workbook whose Master asks for thousands or lakhs)."""
    one = 1.0 / SRC_SCALE
    if v is None or not isinstance(getattr(v, "raw", None), (int, float)) or v.kind == "text":
        return one
    d = v.dec or 0
    stored_rounded = abs(v.raw - round(v.raw, d)) < 1e-7 * max(1.0, abs(v.raw))
    return max(10 ** -d if stored_rounded else 0, one)


def agree(a, b, unit=0):
    """-> 'same' | 'rounding' | 'diff'. unit is the coarser precision of the two figures (never
    finer than one rupee). Within half a unit is the same figure; up to five units is put down to
    rounding of components and listed as such, never passed silently; more is a difference."""
    unit = max(unit, 1.0 / SRC_SCALE)
    d = abs(a - b)
    if d <= 0.5 * unit + 1e-9:
        return "same"
    return "rounding" if d <= 5 * unit + 1e-9 else "diff"


def amt(x):
    from bh_model import fmt_amount
    return fmt_amount(x, 2 if abs(x - round(x)) > 0.004 else 0, True, dash=False)


# ------------------------------------------------------------------ statement lines

def face_lines(sec):
    """Rows of a primary statement as dicts: label, note, cy, py (V objects or None)."""
    lines = []
    for b in sec.blocks:
        if b.kind != "table":
            continue
        t = b.table
        note_ci = next((j for j, k in enumerate(t.colkind) if k == "note"), None)
        amt_ci = [j for j, k in enumerate(t.colkind) if k == "num"]
        if len(amt_ci) < 1:
            continue
        cy_ci = amt_ci[0]; py_ci = amt_ci[1] if len(amt_ci) > 1 else None
        for row in t.body:
            by = {it.ci: it for it in row.items}
            note = by.get(note_ci)
            lines.append(dict(label=row.label(), note=(note.text.strip() if note is not None else ""),
                              cy=by.get(cy_ci) if _num(by.get(cy_ci)) else None,
                              py=by.get(py_ci) if py_ci is not None and _num(by.get(py_ci)) else None,
                              kind=row.kind, row=row))
    return lines


def find(lines, pattern, last=False):
    rx = re.compile(pattern, re.I)
    hits = [l for l in lines if rx.search(l["label"]) and (l["cy"] is not None or l["py"] is not None)]
    return (hits[-1] if last else hits[0]) if hits else None


def notes_index(pack):
    """note number -> tables under that level-1 heading ('main' = before any sub-heading), each
    with the caption (heading or bold line) printed just above it in 'caps'."""
    idx, cur, order, cap = {}, None, [], ""
    for sec in pack.sections:
        if sec.key in ("bs", "pl", "cfs"):
            continue
        for b in sec.blocks:
            if b.kind == "heading" and b.level == 1 and b.num:
                cur = b.num; order.append((cur, b.text, sec.sheet)); cap = b.text
                idx.setdefault(cur, {"title": b.text, "main": [], "all": [], "sub": False, "caps": []})
            elif b.kind == "heading" and cur:
                idx[cur]["sub"] = True; cap = b.text
            elif b.kind == "para" and getattr(b, "bold", False):
                cap = b.text
            elif b.kind == "table" and cur:
                idx[cur]["all"].append(b.table); idx[cur]["caps"].append(cap)
                if not idx[cur]["sub"]:
                    idx[cur]["main"].append(b.table)
    return idx, order


MONTHS = "jan feb mar apr may jun jul aug sep oct nov dec".split()


def date_key(text):
    """(day, month, 2-digit year) of the first date in a caption, or None."""
    m = re.search(r"(\d{1,2})(?:st|nd|rd|th)?[\s\-/.,]+([A-Za-z]{3,9})[\s\-/.,]+(\d{2,4})", text or "")
    if m and m.group(2)[:3].lower() in MONTHS:
        return int(m.group(1)), m.group(2)[:3].lower(), int(m.group(3)) % 100
    return None


def period_keys(pack):
    """Balance-sheet dates of the two periods, read from the balance sheet's own column headers."""
    for sec in pack.sections:
        if sec.key != "bs":
            continue
        for b in sec.blocks:
            if b.kind == "table":
                ks = [k for row in b.table.head for it in row.items for k in [date_key(it.text)] if k]
                if ks:
                    return ks[0], (ks[1] if len(ks) > 1 else None)
    return None, None


def col_period(t, keys, cap=""):
    """column index -> 'cy' / 'py' for columns headed by a balance-sheet date. A table whose header
    has no such date belongs wholly to the period named in its caption (an ageing schedule 'as
    at ...'); failing that, its last two amount columns are taken as current and previous."""
    out = {}
    for row in t.head:
        for it in row.items:
            k = date_key(it.text)
            if k and k in keys and keys.index(k) < 2:
                for j in range(it.ci, it.ci + (it.span or 1)):
                    out[j] = ("cy", "py")[keys.index(k)]
    if not out and date_key(cap) in keys[:2]:
        return {j: ("cy", "py")[keys.index(date_key(cap))] for j, k in enumerate(t.colkind) if k == "num"}
    if not out:
        c, p = period_cols(t)
        if c is not None:
            out = {c: "cy", p: "py"}
    return out


def period_cols(t):
    nums = [j for j, k in enumerate(t.colkind) if k == "num"]
    return (nums[-2], nums[-1]) if len(nums) >= 2 else (None, None)


def hidden_leaves(sh, r, c, depth=0):
    """Hidden, non-zero amounts feeding a printed total. Not counted: helper cells outside the
    print area, a hidden subtotal whose own components are looked at instead, and a hidden cell
    that only repeats a figure from another sheet (it is printed there)."""
    cell = sh.cells.get((r, c))
    v = None if cell is None else cell.v
    if r not in sh.hidden_rows or isinstance(v, bool) or not isinstance(v, (int, float)) or abs(v) < 0.5:
        return []
    if sh.area and not (sh.area[0] <= c <= sh.area[2]):
        return []
    f = cell.formula or ""
    if "!" in f:
        return []
    comps = parse_sum(f) if f else None
    if comps and depth < 4:
        return [x for _, r2, c2 in comps for x in hidden_leaves(sh, r2, c2, depth + 1)]
    return [(r, c, v)]


# ------------------------------------------------------------------ the checks

def run(book, pack, master, src_scale=1):
    global SRC_SCALE
    SRC_SCALE = src_scale
    del PAIRS[:]
    out = []
    secs = {s.key: s for s in pack.sections}
    L = {k: face_lines(secs[k]) for k in ("bs", "pl", "cfs") if k in secs}
    printed = {}
    for sec in pack.sections:
        for b in sec.blocks:
            if b.kind == "table":
                for row in b.table.head + b.table.body:
                    for it in row.items:
                        printed[it.src] = (it, row)
        if sec.sign:
            for row in sec.sign.body:
                for it in row.items:
                    printed[it.src] = (it, row)

    def cmp2(name, a, b, what):
        """Compare two statement lines for both periods."""
        res, worst = [], "same"
        for p in ("cy", "py"):
            x, y = a.get(p), b.get(p)
            if x is None or y is None:
                continue
            r = agree(x.raw, y.raw, max(unit_of(x), unit_of(y)))
            pair(f"{what}, {'current' if p == 'cy' else 'previous'} period", [x.src], [y.src], max(unit_of(x), unit_of(y)))
            res.append(f"{'current' if p == 'cy' else 'previous'} period {amt(x.raw)} vs {amt(y.raw)}"
                       + ("" if r == "same" else f" (difference {amt(x.raw - y.raw)})"))
            worst = max(worst, r, key=["same", "rounding", "diff"].index)
        if not res:
            return Check(name, NOTDONE, f"{what}: no comparable amounts found")
        st = {"same": PASS, "rounding": PASS, "diff": FAIL}[worst]
        note = " — within rounding of the source amounts" if worst == "rounding" else ""
        return Check(name, st, f"{what}: " + "; ".join(res) + note)

    # 1 balance sheet balances
    if "bs" in L:
        ta = find(L["bs"], r"^\s*total assets")
        tel = find(L["bs"], r"^\s*total (equity and liabilit|liabilit|equity & liabilit)")
        if ta and tel:
            out.append(cmp2("Total assets agree with total equity and liabilities", ta, tel,
                            "Total Assets vs Total Equity and Liabilities"))
        else:
            out.append(Check("Total assets agree with total equity and liabilities", NOTDONE,
                             "could not locate both total lines on the balance sheet"))
    else:
        out.append(Check("Total assets agree with total equity and liabilities", NOTDONE, "no balance sheet"))

    # 2 arithmetic of printed totals that are plain same-sheet sums
    ok, bad, hidden_in = 0, [], []
    for ref, (it, row) in printed.items():
        if not _num(it) or not it.formula:
            continue
        comps = parse_sum(it.formula)
        if not comps:
            continue
        sh = book.sheets[ref.split("!")[0]]
        tot, usable = 0.0, True
        for sign, r, c in comps:
            v = sh.val(r, c)
            if v is None or v == "" or isinstance(v, str) and not v.strip():
                continue
            if isinstance(v, bool) or not isinstance(v, (int, float)):
                usable = False; break
            tot += sign * v
            for hr, hc, hv in hidden_leaves(sh, r, c):
                hidden_in.append(f"{ref} ({row.label()}) includes hidden row {sh.ref(hr, hc)} = {amt(hv)}")
        if not usable:
            continue
        if abs(tot - it.raw) < 0.51 * unit_of(it) or abs(tot - it.raw) < 1e-6 * max(1, abs(tot)):
            ok += 1
        else:
            bad.append(f"{ref} '{row.label()}': shows {amt(it.raw)}, components add to {amt(tot)}")
    out.append(Check("Subtotals and totals are arithmetically correct (formula sums)", FAIL if bad else (PASS if ok else NOTDONE),
                     f"{ok} printed totals re-added from their components" + (f"; {len(bad)} do not agree" if bad else ""), bad))
    if hidden_in:
        out.append(Check("Printed totals that include hidden rows", WARN,
                         "the total prints but a non-zero component row is hidden by the utility", hidden_in[:40]))

    # 2b profit and loss chain (these totals pull from helper columns, so they are re-added here)
    if "pl" in L:
        out.extend(pl_chain(L["pl"]))

    # 3 profit agrees with reserves note
    idx, order = notes_index(pack)
    if "pl" in L:
        pat = find(L["pl"], r"profit\s*/?\s*\(?loss\)?.*(after tax|for the (year|period))|^\s*profit after tax", last=True)
        hit = None
        for num, info in idx.items():
            for t in info["all"]:
                c, p = period_cols(t)
                if c is None:
                    continue
                for row in t.body:
                    if re.search(r"profit.*(during|for) the (year|period)|surplus.*for the (year|period)", row.label(), re.I) \
                            and re.search(r"reserve|surplus|equity", info["title"], re.I):
                        by = {it.ci: it for it in row.items}
                        hit = (num, dict(label=row.label(), cy=by.get(c) if _num(by.get(c)) else None,
                                         py=by.get(p) if _num(by.get(p)) else None))
                        break
                if hit:
                    break
            if hit:
                break
        if pat and hit:
            out.append(cmp2("Profit for the year agrees with the reserves movement", pat, hit[1],
                            f"P&L '{pat['label']}' vs note {hit[0]} '{hit[1]['label']}'"))
        else:
            out.append(Check("Profit for the year agrees with the reserves movement", NOTDONE,
                             "profit line or the reserves movement line was not found"))

    # 4 cash flow
    if "cfs" in L:
        out.extend(cfs_checks(L["cfs"], L.get("bs", [])))
    else:
        out.append(Check("Cash flow statement reconciles", NOTDONE, "no cash flow statement in the pack"))

    # 5 statement figures agree with notes
    keys = period_keys(pack)
    out.append(face_vs_notes(L, idx, keys))
    out.append(ageing_checks(L, idx, keys))

    # 6 note numbering and cross references
    probs = []
    nums = [int(n) for n, _, _ in order if n.isdigit()]
    dup = [n for n, c in Counter(nums).items() if c > 1]
    if dup:
        probs.append(f"note number(s) used more than once: {sorted(dup)}")
    if nums and nums != sorted(nums):
        probs.append("note numbers are not in ascending order")
    if nums:
        gaps = sorted(set(range(min(nums), max(nums) + 1)) - set(nums))
        if gaps:
            probs.append(f"missing note number(s) in the sequence: {gaps}")
    refs, broken = set(), False
    for k, lines in L.items():
        for l in lines:
            if re.fullmatch(r"\d+", l["note"]):
                refs.add(int(l["note"]))
                if int(l["note"]) not in nums:
                    broken = True
                    probs.append(f"{k.upper()} line '{l['label']}' refers to note {l['note']}, which is not in the notes")
            m = re.fullmatch(r"(\d+)\s*-\s*(\d+)", l["note"])
            if m and nums and int(m.group(2)) != max(nums):
                probs.append(f"'{l['label']}' says notes {l['note']} but the last note printed is {max(nums)}")
    out.append(Check("Note numbers and cross-references are consistent",
                     FAIL if broken else (WARN if probs else (PASS if nums else NOTDONE)),
                     f"{len(nums)} numbered notes ({min(nums) if nums else '-'} to {max(nums) if nums else '-'}); "
                     f"{len(refs)} distinct note references on the statements", probs))

    # 7 dates and units
    out.append(dates_units(pack, L))

    # 8 formula errors / missing caches in printed cells
    errs = [f"{r}: {e}" for r, e in book.errors if r in printed]
    for ref, (it, row) in printed.items():
        if isinstance(it.raw, str) and it.kind != "text":
            errs.append(f"{ref}: {it.raw}")
    out.append(Check("No formula errors in printed cells", FAIL if errs else PASS,
                     f"{len(printed)} printed cells examined" + (f"; {len(errs)} hold an error value (printed as the error, never as zero)" if errs else ""),
                     sorted(set(errs))[:40]))
    nc = [r for r in book.nocache if r in printed]
    if nc:
        out.append(Check("Formula cells with no cached result in the .xlsb", WARN,
                         "values for these cells come from the LibreOffice recalculation of the working copy", nc[:40]))
    df = [f"{r}: Excel cache {x!r} / LibreOffice {l!r}" for r, x, l in book.diffs if r in printed]
    out.append(Check("Excel cached values against a LibreOffice recalculation of a working copy", WARN if df else PASS,
                     (f"{len(df)} printed cells differ; the Excel value is the one printed" if df else
                      "no printed cell differs"), df[:40]))

    # 9 hidden rows
    hid = [(s.sheet, h) for s in pack.sections for h in s.hidden_nonzero]
    if hid:
        out.append(Check("Hidden rows holding non-zero amounts (not printed)", INFO,
                         f"{len(hid)} hidden rows inside the print areas carry amounts; they follow the utility's own hide rule",
                         [f"{ref} = {amt(v)}  {lab}" for _, (ref, v, lab) in hid[:25]]))
    st = [f"{a}: {b}" for a, b in master.get("status", []) if not re.search(r"^(grouping done|notes ready|annexures ready|.*\bok)$", b, re.I)]
    if st:
        out.append(Check("Utility's own status flags (Master sheet)", INFO, "as left in the workbook", st))
    return out


def pl_chain(lines):
    out = []
    def idx(pattern):
        rx = re.compile(pattern, re.I)
        return next((i for i, l in enumerate(lines) if rx.search(l["label"])), None)
    ti = idx(r"^\s*total (income|revenue)")
    te = idx(r"^\s*total expenses")
    res = []
    def addup(name, lo, hi, target, sign=1):
        for p in ("cy", "py"):
            t = lines[target][p]
            if t is None:
                continue
            s = sum(l[p].raw for l in lines[lo:hi] if l[p] is not None and l["kind"] != "total")
            r = agree(s * sign, t.raw, unit_of(t))
            res.append((r, f"{name} {'CY' if p == 'cy' else 'PY'}: lines add to {amt(s)}, statement shows {amt(t.raw)}"))
    if ti is not None:
        addup("Total income", 0, ti, ti)
    if ti is not None and te is not None:
        addup("Total expenses", ti + 1, te, te)
        pb = next((i for i in range(te + 1, len(lines)) if re.search(r"profit.*before", lines[i]["label"], re.I)
                   and lines[i]["cy"] is not None), None)
        if pb is not None:
            for p in ("cy", "py"):
                a, b, c = lines[ti][p], lines[te][p], lines[pb][p]
                if a and b and c:
                    r = agree(a.raw - b.raw, c.raw, unit_of(c))
                    res.append((r, f"{lines[pb]['label']} {'CY' if p == 'cy' else 'PY'}: income less expenses {amt(a.raw - b.raw)}, statement shows {amt(c.raw)}"))
    pbt = idx(r"^\s*profit\s*/?\s*\(?loss\)?\s*before tax|^\s*profit before tax")
    pat = next((i for i in range((pbt or 0) + 1, len(lines)) if re.search(r"profit.*(after tax|for the (year|period))", lines[i]["label"], re.I)
                and lines[i]["cy"] is not None), None) if pbt is not None else None
    if pbt is not None and pat is not None:
        for p in ("cy", "py"):
            a, c = lines[pbt][p], lines[pat][p]
            if a and c:
                tax = sum(l[p].raw for l in lines[pbt + 1:pat] if l[p] is not None and l["kind"] != "total")
                r = agree(a.raw - tax, c.raw, unit_of(c))
                res.append((r, f"{lines[pat]['label']} {'CY' if p == 'cy' else 'PY'}: profit before tax less tax {amt(a.raw - tax)}, statement shows {amt(c.raw)}"))
    if not res:
        return [Check("Profit and loss totals re-added", NOTDONE, "expected total lines not found")]
    bad = [d for r, d in res if r == "diff"]
    rnd = [d for r, d in res if r == "rounding"]
    return [Check("Profit and loss totals re-added", FAIL if bad else PASS,
                  f"{len(res)} comparisons; {len(bad)} disagree" + (f"; {len(rnd)} within rounding" if rnd else ""),
                  bad + ["within rounding — " + d for d in rnd])]


def cfs_checks(lines, bs):
    out = []
    op = find(lines, r"^\s*opening balance of cash|cash and cash equivalents at (the )?beginning")
    ni = find(lines, r"^\s*net (increase|decrease|\(decrease\))")
    cl = find(lines, r"^\s*closing balance of cash|cash and cash equivalents at (the )?end")
    res = []
    def rec(r, d):
        res.append((r, d))
    if op and ni and cl:
        i0, i1 = lines.index(ni), lines.index(cl)
        between = lines[i0:i1] if i0 < i1 else [op, ni]      # net movement, opening, and any exchange difference line
        for p in ("cy", "py"):
            if op[p] and ni[p] and cl[p]:
                s = sum(l[p].raw for l in between if l[p] is not None)
                r = agree(s, cl[p].raw, unit_of(cl[p]))
                rec(r, f"opening + net movement (+ exchange difference) = closing ({'CY' if p == 'cy' else 'PY'}): rows above add to {amt(s)} vs {cl[p].src} {amt(cl[p].raw)}; difference {amt(s - cl[p].raw)}")
        if op["cy"] and cl["py"]:
            r = agree(op["cy"].raw, cl["py"].raw, unit_of(op["cy"]))
            pair("Cash flow: current-year opening vs previous-year closing", [op["cy"].src], [cl["py"].src], unit_of(op["cy"]))
            rec(r, f"current-year opening {op['cy'].src} {amt(op['cy'].raw)} vs previous-year closing {cl['py'].src} {amt(cl['py'].raw)}; difference {amt(op['cy'].raw - cl['py'].raw)}")
    nets = [l for l in lines if re.search(r"^\s*net cash.*(operating|investing|financing) activities", l["label"], re.I)]
    if ni and len(nets) == 3:
        for p in ("cy", "py"):
            if ni[p] and all(n[p] for n in nets):
                s = sum(n[p].raw for n in nets)
                rec(agree(s, ni[p].raw, unit_of(ni[p])), f"operating + investing + financing = net movement ({'CY' if p == 'cy' else 'PY'}): {amt(s)} vs {ni[p].src} {amt(ni[p].raw)}; difference {amt(s - ni[p].raw)}")
    comp = find(lines, r"cash and cash equivalents as per (the )?cash flow")
    if comp and cl:
        for p in ("cy", "py"):
            if comp[p] and cl[p]:
                pair(f"Cash flow: closing balance vs components of cash ({'CY' if p == 'cy' else 'PY'})", [cl[p].src], [comp[p].src], unit_of(cl[p]))
                rec(agree(comp[p].raw, cl[p].raw, unit_of(cl[p])), f"closing balance vs components of cash ({'CY' if p == 'cy' else 'PY'}): {cl[p].src} {amt(cl[p].raw)} vs {comp[p].src} {amt(comp[p].raw)}; difference {amt(cl[p].raw - comp[p].raw)}")
    asbs = find(lines, r"as per (the )?balance sheet")
    bsc = find(bs, r"cash and (cash equivalents|bank)")
    if asbs and bsc:
        for p in ("cy", "py"):
            if asbs[p] and bsc[p]:
                pair(f"Cash flow: cash per reconciliation vs balance sheet ({'CY' if p == 'cy' else 'PY'})", [asbs[p].src], [bsc[p].src], unit_of(bsc[p]))
                rec(agree(asbs[p].raw, bsc[p].raw, unit_of(bsc[p])), f"cash per cash flow reconciliation vs balance sheet ({'CY' if p == 'cy' else 'PY'}): {asbs[p].src} {amt(asbs[p].raw)} vs {bsc[p].src} {amt(bsc[p].raw)}; difference {amt(asbs[p].raw - bsc[p].raw)}")
    elif cl and bsc and not comp:
        for p in ("cy", "py"):
            if cl[p] and bsc[p]:
                rec(agree(cl[p].raw, bsc[p].raw, unit_of(bsc[p])), f"closing cash vs balance sheet cash line ({'CY' if p == 'cy' else 'PY'}): {cl[p].src} {amt(cl[p].raw)} vs {bsc[p].src} {amt(bsc[p].raw)}; difference {amt(cl[p].raw - bsc[p].raw)}")
    if not res:
        return [Check("Cash flow statement reconciles", NOTDONE, "opening / movement / closing lines not found")]
    bad = [d for r, d in res if r == "diff"]
    rnd = [d for r, d in res if r == "rounding"]
    return [Check("Cash flow statement reconciles (opening, movements, closing, cash per balance sheet)",
                  FAIL if bad else PASS, f"{len(res)} comparisons; {len(bad)} disagree" + (f"; {len(rnd)} within rounding" if rnd else ""),
                  bad + ["within rounding — " + d for d in rnd])]


def face_groups(L):
    """(statement, note number) -> the statement lines that carry that note reference. A caption
    row holding only the reference passes it to the amount lines directly beneath it."""
    groups = {}
    for key, lines in L.items():
        cur = None
        for l in lines:
            if re.fullmatch(r"\d+", l["note"]):
                g = groups.setdefault((key, l["note"]), [])
                if l["cy"] is not None or l["py"] is not None:
                    g.append(l); cur = None
                else:
                    cur = l["note"]
            elif cur and l["kind"] == "line" and (l["cy"] is not None or l["py"] is not None) and not l["note"]:
                groups[(key, cur)].append(l)
            else:
                cur = None
    return groups


def note_figures(info, keys):
    """Per period: every amount of the note in that period's columns, and the totals of its main
    tables, each as (value, source cell)."""
    figs = {"cy": [], "py": []}; totals = {"cy": [], "py": []}
    for t, cap in zip(info["all"], info["caps"]):
        cmap = col_period(t, keys, cap)
        for row in t.body:
            for it in row.items:
                p = cmap.get(it.ci)
                if p and _num(it) and it.kind == "num":
                    figs[p].append((it.raw, it.src, unit_of(it)))
                    if t in info["main"] and TOTAL_RE.match(row.label()) and not re.match(r"^\s*sub", row.label(), re.I):
                        totals[p].append((it.raw, it.src, unit_of(it)))
    return figs, totals


def face_vs_notes(L, idx, keys):
    """Per statement and note reference, period by period: the statement amounts against the total
    of the note; failing that, each statement line against a figure of the same period inside the
    note. A line that matches nothing is listed with the nearest figure and both cells."""
    ok, rnd, loose, bad, skipped = [], [], [], [], []
    rank = ["same", "rounding", "diff"].index
    for (key, num), members in sorted(face_groups(L).items(), key=lambda kv: (int(kv[0][1]), kv[0][0])):
        info = idx.get(num)
        tag = f"note {num}" + (f" ({info['title']})" if info else "") + f" on {key.upper()}"
        if not members:
            continue
        if not info or not info["all"]:
            skipped.append(f"{tag}: no table under the note heading")
            continue
        figs, totals = note_figures(info, keys)
        verdict, how = None, "total"
        for p, pname in (("cy", "current period"), ("py", "previous period")):
            face = [(m[p], m) for m in members if m[p] is not None]
            if not face or not figs[p]:
                continue
            fsum = sum(v.raw for v, _ in face)
            unit = sum(unit_of(v) for v, _ in face) if len(face) > 1 else unit_of(face[0][0])
            cands = [(x, u, [sr]) for x, sr, u in totals[p]]
            if len(cands) > 1:
                cands.append((sum(c[0] for c in cands), sum(c[1] for c in cands), [c[2][0] for c in cands]))
            hit = min(cands, key=lambda c: rank(agree(fsum, c[0], max(unit, c[1]))), default=None)
            best = agree(fsum, hit[0], max(unit, hit[1])) if hit else "diff"
            if best != "diff":
                pair(f"{tag}, {pname}: statement vs note total", [v.src for v, _ in face], hit[2], max(unit, hit[1]), "face")
            else:
                how = "line"; best = "same"
                for v, m in face:
                    near = min(figs[p], key=lambda f: abs(f[0] - v.raw))
                    r = agree(v.raw, near[0], max(unit_of(v), near[2]))
                    pair(f"{tag}, {pname}: '{clean(m['label'])}' vs note figure", [v.src], [near[1]], max(unit_of(v), near[2]), "face")
                    best = max(best, r, key=rank)
                    if r == "diff":
                        bad.append(f"{tag}, {pname}: {v.src} '{clean(m['label'])}' {amt(v.raw)} vs nearest note figure "
                                   f"{near[1]} {amt(near[0])}; difference {amt(v.raw - near[0])}")
            verdict = max(verdict or "same", best, key=rank)
        if verdict is None:
            skipped.append(f"{tag}: nothing comparable in the note")
        elif verdict == "same":
            (ok if how == "total" else loose).append(num)
        elif verdict == "rounding":
            rnd.append(num)
    detail = f"{len(ok)} references agree with the note total"
    if loose:
        detail += f"; {len(loose)} matched line by line to figures inside the note (notes {', '.join(loose)})"
    if rnd:
        detail += f"; {len(rnd)} agree within rounding (notes {', '.join(rnd)})"
    if bad:
        detail += f"; {len(bad)} statement figure(s) disagree"
    if skipped:
        detail += f"; {len(skipped)} not compared"
    st = FAIL if bad else (PASS if ok or rnd or loose else NOTDONE)
    return Check("Main statement figures agree with their supporting notes", st, detail, bad + ["not compared — " + s for s in skipped])


AGEING_RX = re.compile(r"\bage?ing\b", re.I)


def ageing_checks(L, idx, keys):
    """Each ageing schedule's total against its parent: the total of the note it sits under and
    the balance-sheet line(s), for the period the schedule is headed with."""
    groups = face_groups({"bs": L.get("bs", [])})
    res, n = [], 0
    for num, info in idx.items():
        figs, totals = note_figures(info, keys)
        for t, cap in zip(info["all"], info["caps"]):
            if not AGEING_RX.search(cap or "") or not t.head:
                continue
            tcols = [it.ci for it in t.head[-1].items if clean(it.text).lower() == "total"] or \
                    [it.ci for row in t.head for it in row.items if clean(it.text).lower() == "total"]
            if not tcols:
                continue
            k = date_key(cap)
            if len(tcols) == 1 and k in keys[:2]:
                per = {tcols[0]: ("cy", "py")[keys.index(k)]}
            elif len(tcols) == 2:
                per = {tcols[0]: "cy", tcols[1]: "py"}       # the utility prints current period first
            else:
                res.append(("skip", f"note {num} '{clean(cap)}': period of the schedule could not be read"))
                continue
            for ci, p in per.items():
                trow = [r for r in t.body if TOTAL_RE.match(r.label()) and not re.match(r"^\s*sub", r.label(), re.I)]
                rows = trow[-1:] or [r for r in t.body if r.kind == "line"]
                cells = [it for r in rows for it in r.items if it.ci == ci and _num(it)]
                if not cells:
                    continue
                val = sum(c.raw for c in cells); src = cells[0].src if len(cells) == 1 else f"{cells[0].src}..{cells[-1].src}"
                pname = "current period" if p == "cy" else "previous period"
                # parent: CWIP / intangibles under development -> that balance-sheet line; otherwise the note
                m = re.search(r"capital work.in.progress|cwip|intangible assets? under development", cap, re.I)
                parents = []
                if m:
                    rx = r"intangible assets? under development" if "intang" in m.group(0).lower() else r"capital work.in.progress"
                    line = find(L.get("bs", []), rx)
                    if line and line[p] is not None:
                        parents.append((line[p].raw, [line[p].src], "balance sheet", unit_of(line[p])))
                else:
                    for x, sr, u in totals[p][:1] if len(totals[p]) == 1 else []:
                        parents.append((x, [sr], f"note {num} total", u))
                    face = [l[p] for l in groups.get(("bs", num), []) if l[p] is not None]
                    if face:
                        parents.append((sum(v.raw for v in face), [v.src for v in face], "balance sheet", sum(unit_of(v) for v in face)))
                if not parents:
                    res.append(("skip", f"note {num} '{clean(cap)}' ({pname}): no parent figure found for {src} {amt(val)}"))
                    continue
                n += 1
                for x, srs, what, u in parents:
                    pair(f"Ageing: note {num} '{clean(cap)}', {pname}: schedule total vs {what}", [c.src for c in cells], srs,
                         max(u, sum(unit_of(c) for c in cells)))
                if len(parents) == 2 and agree(parents[0][0], parents[1][0], max(parents[0][3], parents[1][3])) == "same":
                    parents = [(parents[0][0], ["+".join(parents[0][1]) + " (= balance sheet " + "+".join(parents[1][1]) + ")"],
                                parents[0][2], max(parents[0][3], parents[1][3]))]
                for x, srs, what, u in parents:
                    r = agree(val, x, max(u, sum(unit_of(c) for c in cells)))
                    if r != "same":
                        res.append((r, f"note {num} '{clean(cap)}', {pname}: schedule total {src} {amt(val)} vs {what} {'+'.join(srs)} {amt(x)}; difference {amt(val - x)}"))
    bad = [d for r, d in res if r == "diff"]
    rnd = [d for r, d in res if r == "rounding"]
    skip = [d for r, d in res if r == "skip"]
    if not n and not skip:
        return Check("Ageing schedules agree with their note and the balance sheet", NOTDONE, "no ageing schedule is printed")
    return Check("Ageing schedules agree with their note and the balance sheet", FAIL if bad else (PASS if n else NOTDONE),
                 f"{n} schedule totals compared; {len(bad)} disagree" + (f"; {len(rnd)} within rounding" if rnd else "")
                 + (f"; {len(skip)} not compared" if skip else ""),
                 bad + ["within rounding — " + d for d in rnd] + ["not compared — " + d for d in skip])


DATE_RX = re.compile(r"\d{1,2}[\s\-/.]+[A-Za-z]{3,9}[\s\-/.,]+\d{2,4}|\d{1,2}[\-/.]\d{1,2}[\-/.]\d{2,4}")


def dates_units(pack, L):
    probs, seen = [], {}
    for sec in pack.sections:
        for b in sec.blocks:
            if b.kind != "table" or not b.table.head:
                continue
            for row in b.table.head:
                for it in row.items:
                    if it.kind == "text" and re.search(r"as at|ended", it.text, re.I):
                        for d in DATE_RX.findall(it.text):
                            seen.setdefault(clean(d), set()).add(sec.sheet)
    if len(seen) > 2:
        main = sorted(seen, key=lambda d: -len(seen[d]))[:2]
        for d in seen:
            if d not in main:
                probs.append(f"period label '{d}' appears on {', '.join(sorted(seen[d]))} but the statements are for {' and '.join(main)}")
    units = Counter()
    for sec in pack.sections:
        if sec.units:
            units[clean(sec.units)] += 1
        for b in sec.blocks:
            if b.kind == "heading" and b.units:
                units[clean(b.units)] += 1
    if len(units) > 1:
        probs.append("more than one units caption in the pack: " + ", ".join(f"'{u}' x{n}" for u, n in units.items()))
    return Check("Dates, units and period labels are consistent", WARN if probs else PASS,
                 f"period labels found: {', '.join(sorted(seen)) or 'none'}; units caption: {', '.join(units) or 'none'}", probs)


# ------------------------------------------------------------------ rounding differences

def rounding_differences(book, pack, scale, dec):
    """Where the printed (rounded) components of a total do not add to the printed total."""
    printed = {}
    for sec in pack.sections:
        for b in sec.blocks:
            if b.kind == "table":
                for row in b.table.body:
                    for it in row.items:
                        printed[it.src] = (it, row)
    out = []
    for ref, (it, row) in printed.items():
        if it.kind != "num" or not it.formula or not isinstance(it.raw, (int, float)):
            continue
        comps = parse_sum(it.formula)
        if not comps or len(comps) < 2:
            continue
        sh = book.sheets[ref.split("!")[0]]
        tot_shown = shown(it, scale, dec)
        s, usable = 0, True
        for sign, r, c in comps:
            cref = sh.ref(r, c)
            v = sh.val(r, c)
            if v is None or v == "" or isinstance(v, str):
                continue
            if cref in printed:
                s += sign * shown(printed[cref][0], scale, dec)
            else:
                d = dec if (it.money and scale != 1) else (it.dec or 0)
                s += sign * quant(v / (scale if it.money else 1), d)
        if s != tot_shown:
            out.append((ref, row.label(), tot_shown, s, tot_shown - s))
    return out


# ------------------------------------------------------------------ produced PDF

def pdf_layout(pdf_path, margins, face_pages=()):
    """Page size, text inside the margins, overlapping words, sparse pages."""
    import pymupdf as fitz
    doc = fitz.open(pdf_path)
    mm = 72 / 25.4
    probs, sizes, fill = [], set(), []
    for pno, page in enumerate(doc, 1):
        w, h = page.rect.width, page.rect.height
        sizes.add((round(w / mm), round(h / mm)))
        if abs(w / mm - 210) > 0.6 or abs(h / mm - 297) > 0.6 or page.rotation:
            probs.append(f"page {pno}: size {w / mm:.1f} x {h / mm:.1f} mm, not A4 portrait")
        words = [x for x in page.get_text("words") if x[3] - x[1] < 40 * mm]     # the DRAFT watermark is not content
        body = [x for x in words if x[1] > (margins["top"] - 1) * mm and x[3] < h - (margins["bottom"] - 1) * mm]
        for x0, y0, x1, y1, word, *_ in words:
            if x0 < (margins["left"] - 0.8) * mm or x1 > w - (margins["right"] - 0.8) * mm or y0 < 4 * mm or y1 > h - 4 * mm:
                probs.append(f"page {pno}: '{word}' lies outside the page margins")
        srt = sorted(body, key=lambda x: (round((x[1] + x[3]) / 2 / 3), x[0]))
        for a, b in zip(srt, srt[1:]):
            if min(a[3], b[3]) - max(a[1], b[1]) > 0.5 * min(a[3] - a[1], b[3] - b[1]) and a[2] - b[0] > 0.8 and b[2] > a[0]:
                probs.append(f"page {pno}: '{a[4]}' overlaps '{b[4]}'")
        if body:
            bottom = max(x[3] for x in body)
            fill.append((pno, (bottom - margins["top"] * mm) / (h - (margins["top"] + margins["bottom"]) * mm)))
    sparse = [f"page {p}: only {f:.0%} of the page height is used" for p, f in fill[:-1] if f < 0.45 and p not in face_pages]
    n = len(doc)
    doc.close()
    return dict(pages=n, sizes=sizes, problems=probs[:60], sparse=sparse, nprob=len(probs))


def pdf_text_compare(pdf_path, pack):
    """Every figure and caption of the model must be present in the PDF's extracted text."""
    import pymupdf as fitz
    doc = fitz.open(pdf_path)
    page_words = [[w[4] for w in page.get_text("words")] for page in doc]
    doc.close()
    got = Counter(w for ws in page_words for w in ws)
    squashed = "".join(w for ws in page_words for w in ws)
    page_sets = [set(ws) for ws in page_words]
    figs, texts, head_tokens = [], [], set()
    for sec in pack.sections:
        texts.extend(sec.head_lines)
        for b in sec.blocks:
            if b.kind in ("para", "heading"):
                texts.append(b.text)
            elif b.kind == "table":
                for row in b.table.head:
                    for it in row.items:
                        head_tokens.update(it.text.split())
                        texts.append(it.text)
                for row in b.table.body:
                    for it in row.items:
                        (figs if it.kind != "text" else texts).append(it.text)
        if sec.sign:
            for row in sec.sign.body:
                for it in row.items:
                    texts.append(it.text)
    expect = Counter()
    for f in figs:
        for tok in f.split():
            expect[tok] += 1
    text_tokens = Counter(tok for t in texts for tok in t.split())
    missing, extra = [], []
    for tok, n in expect.items():
        if tok in ("–", ""):
            continue
        want = n + text_tokens.get(tok, 0) if len(tok) >= 4 else n
        have = got.get(tok, 0)
        if have < n:
            missing.append(f"'{tok}' expected {n} time(s), found {have}")
        elif len(tok) >= 6 and have > want and tok not in head_tokens:
            extra.append(f"'{tok}' expected {want} time(s), found {have}")
    lost = []
    for t in texts:
        if not t.strip():
            continue
        if "".join(t.split()) in squashed:
            continue
        ws = set(t.split())
        if any(ws <= ps for ps in page_sets):
            continue
        lost.append(t[:90])
    return dict(figures=sum(expect.values()), distinct=len(expect), missing=missing, extra=extra,
                captions=len(texts), captions_missing=lost)


# ------------------------------------------------------------------ nothing dropped unseen

def source_coverage(book, pack, pdf_missing=()):
    """Every row of the utility's printable sheets that carries text or an amount inside the print
    area is either in the pack or left out for a stated reason. -> dict(sheets, printed, reasons, unexplained).
    The pack's own lines are in turn compared with the PDF's text (pdf_text_compare), so a row
    counted as printed here is a row on paper."""
    used = {}
    def take(src):
        m = re.match(r"(.+)!\$?([A-Z]+)\$?(\d+)$", src or "")
        if m:
            used.setdefault(m.group(1), set()).add(int(m.group(3)))
    for sec in pack.sections:
        rows = used.setdefault(sec.sheet, set())
        for b in sec.blocks:
            if getattr(b, "r", None):
                rows.add(b.r)
            take(getattr(b, "src", None))
            if b.kind == "table":
                for row in b.table.head + b.table.body:
                    rows.add(row.r)
                    for it in row.items:
                        take(it.src)
        if sec.sign:
            for row in sec.sign.body:
                rows.add(row.r)
        for r in getattr(sec, "head_rows", ()):
            rows.add(r)
    out = dict(sheets={}, printed=0, reasons=Counter(), unexplained=[])
    title = re.compile(r"^(notes (forming part of|to) (the )?financial statements.*|\(?cin\b.*|\(?address\b.*|significant accounting policies and notes.*)$", re.I)
    for sec in pack.sections:
        sh = book.sheets.get(sec.sheet)
        if sh is None or sec.sheet in out["sheets"] or not sh.area:
            continue
        c0, r0, c1, r1 = sh.area
        ent = " ".join(pack.entity.split()).lower()
        heads = {" ".join(x.split()).lower() for x in sec.head_lines}
        n_all = n_print = 0
        for r in range(r0, r1 + 1):
            cells = [(c, sh.cells.get((r, c))) for c in range(c0, c1 + 1) if c not in sh.hidden_cols]
            vals = [(c, x.v) for c, x in cells if x is not None and x.v not in (None, "") and str(x.v).strip() != ""]
            if not vals:
                continue
            n_all += 1
            if r in used.get(sec.sheet, ()):
                n_print += 1; continue
            texts = [" ".join(str(v).split()) for _, v in vals if isinstance(v, str)]
            nums = [v for _, v in vals if isinstance(v, (int, float)) and not isinstance(v, bool)]
            low = [t.lower() for t in texts]
            if r in sh.hidden_rows:
                why = "hidden by the utility, with an amount" if any(abs(v) > 1e-9 for v in nums) else "hidden by the utility, nil or text only"
            elif any("continued" in t for t in low):
                why = "the utility's page-continuation row"
            elif low and all(t in heads or t == ent or title.match(t) or t.startswith(ent) for t in low) and not any(abs(v) > 1e-9 for v in nums):
                why = "sheet title repeated by the utility (entity, CIN, address, notes title): printed once as the page heading"
            elif not any(abs(v) > 1e-9 for v in nums) and not texts:
                why = "nil amounts with no caption"
            elif not any(abs(v) > 1e-9 for v in nums) and nums:
                why = "nil row left out (all-nil row of a wide schedule, nil cash flow line, or empty table)"
            elif not nums and all(re.fullmatch(r"[\W_]*|\(?(rs\.?|in rs\.?|₹|inr|amounts? in).{0,24}\)?", t, re.I) for t in texts):
                why = "units caption or rule line carried on the heading instead"
            elif not nums and low and re.match(r"^(balance sheet|statement of profit|profit and loss|cash flow statement)", low[0]):
                why = "statement title (printed from the repaired title line)"
            elif not nums and len(texts) == 1:
                why = "caption with no amount under it, left out with its nil rows"
            elif not nums and len(texts) >= 2:
                why = "header of a table that has no rows, or the utility's second copy of a header"
            else:
                why = None
            if why:
                out["reasons"][why] += 1
                if texts and not why.startswith("hidden") and not why.startswith("sheet title"):
                    out.setdefault("listed", []).append(f"{sh.ref(r, vals[0][0])}: {texts[0][:60]!r} ({why.split(',')[0]})")
            else:
                out["unexplained"].append(f"{sh.ref(r, vals[0][0])}: " + " | ".join(str(v)[:40] for _, v in vals[:4]))
        out["sheets"][sec.sheet] = (n_all, n_print)
        out["printed"] += n_print
    out["pdf_missing"] = len(pdf_missing)
    return out
