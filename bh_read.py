"""Read a Black Horse utility workbook into plain Python structures.

Values come from the Excel cache in the .xlsb (pyxlsb). Structure that pyxlsb does not expose
(hidden rows/columns, merges, fonts, number formats, print areas, formulas) comes from a
LibreOffice conversion of a *working copy* to .xlsx, read with openpyxl. The two value sets are
compared and every difference in a printable cell is reported; nothing is silently replaced.
"""
import datetime
import hashlib
import re
import shutil
import subprocess
import tempfile
import warnings
from pathlib import Path

HERE = Path(__file__).resolve().parent
CACHE = HERE / ".cache"

ERR_RE = re.compile(r"^#(REF!|DIV/0!|N/A|VALUE!|NAME\?|NUM!|NULL!)|^Err:\d+")
XLSB_ERR = {"0x0": "#NULL!", "0x7": "#DIV/0!", "0xf": "#VALUE!", "0x17": "#REF!",
            "0x1d": "#NAME?", "0x24": "#NUM!", "0x2a": "#N/A"}

# sheets the tool may print or consult; everything else in the utility is working paper
WANTED = {"Master", "Master File", "BS", "P&L", "CFS", "Policies", "Notes_1", "Notes-1", "Notes_2",
          "Notes-2", "Notes2", "Notes_3", "Notes-3", "A_Disc", "A-Disc", "Annexure"}


def col_letter(c):
    s = ""
    while c:
        c, r = divmod(c - 1, 26)
        s = chr(65 + r) + s
    return s


class Cell:
    __slots__ = ("v", "fmt", "bold", "italic", "align", "indent", "formula", "lo")

    def __init__(self):
        self.v = None; self.fmt = "General"; self.bold = False; self.italic = False
        self.align = None; self.indent = 0; self.formula = None; self.lo = None


class Sheet:
    def __init__(self, name):
        self.name = name
        self.state = "visible"
        self.cells = {}          # (row, col) 1-based -> Cell
        self.hidden_rows = set()
        self.hidden_cols = set()
        self.merges = {}         # (r, c) top-left -> (r2, c2)
        self.merge_child = set()
        self.area = None         # (c0, r0, c1, r1) print area
        self.widths = {}         # col -> Excel width
        self.default_width = 8.43

    def width(self, c):
        return self.widths.get(c, self.default_width)

    def val(self, r, c):
        cell = self.cells.get((r, c))
        return None if cell is None else cell.v

    def ref(self, r, c):
        return f"{self.name}!{col_letter(c)}{r}"


class Book:
    def __init__(self):
        self.path = None
        self.sheets = {}
        self.sheet_names = []
        self.diffs = []       # (ref, excel cache, libreoffice) where the two disagree
        self.errors = []      # (ref, error text) formula errors
        self.nocache = []     # refs where a formula has no cached value in the xlsb


def soffice():
    """Path of the LibreOffice program on macOS, Linux or Windows."""
    for c in (shutil.which("soffice"), "/opt/homebrew/bin/soffice", "/Applications/LibreOffice.app/Contents/MacOS/soffice",
              r"C:\Program Files\LibreOffice\program\soffice.exe", r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        if c and Path(c).exists():
            return c
    raise RuntimeError("LibreOffice was not found. Install LibreOffice (it is used to read the workbook and to check the Word file).")


def _convert(path):
    """LibreOffice-convert a private copy of the workbook to xlsx; cached by content hash."""
    CACHE.mkdir(exist_ok=True)
    sha = hashlib.sha1(path.read_bytes()).hexdigest()[:16]
    out = CACHE / f"{sha}.xlsx"
    if out.exists():
        return out
    with tempfile.TemporaryDirectory() as td:
        work = Path(td) / ("in" + path.suffix.lower())
        shutil.copyfile(path, work)   # the original is never opened by LibreOffice
        prof = (CACHE / "lo_profile").resolve().as_uri()
        r = subprocess.run([soffice(), f"-env:UserInstallation={prof}", "--headless", "--convert-to", "xlsx",
                            "--outdir", td, str(work)], capture_output=True, text=True, timeout=600)
        made = Path(td) / "in.xlsx"
        if not made.exists():
            raise RuntimeError(f"LibreOffice could not convert {path.name}: {r.stderr.strip() or r.stdout.strip()}")
        shutil.move(str(made), out)
    return out


def _is_num(x):
    return isinstance(x, (int, float)) and not isinstance(x, bool)


def load(path):
    import openpyxl
    path = Path(path).expanduser().resolve()
    if not path.exists():
        raise FileNotFoundError(path)
    ext = path.suffix.lower()
    if ext not in (".xlsb", ".xlsx", ".xlsm"):
        raise ValueError(f"expected the utility workbook (.xlsb); got {path.name}")
    xlsx = _convert(path) if ext == ".xlsb" else path
    warnings.filterwarnings("ignore")
    wbf = openpyxl.load_workbook(xlsx)                    # formulas + formatting
    wbv = openpyxl.load_workbook(xlsx, data_only=True)    # LibreOffice's view of the values
    book = Book(); book.path = path
    book.sheet_names = wbf.sheetnames
    for ws in wbf.worksheets:
        if ws.title not in WANTED:
            continue
        sh = Sheet(ws.title); sh.state = ws.sheet_state
        wv = wbv[ws.title]
        if ws.sheet_format.defaultColWidth:
            sh.default_width = ws.sheet_format.defaultColWidth
        for d in ws.column_dimensions.values():
            lo, hi = d.min or 0, d.max or 0
            for c in range(lo, min(hi, lo + 300) + 1):
                if d.hidden:
                    sh.hidden_cols.add(c)
                if d.width:
                    sh.widths[c] = d.width
        for r, d in ws.row_dimensions.items():
            if d.hidden:
                sh.hidden_rows.add(r)
        for m in ws.merged_cells.ranges:
            sh.merges[(m.min_row, m.min_col)] = (m.max_row, m.max_col)
            for r in range(m.min_row, m.max_row + 1):
                for c in range(m.min_col, m.max_col + 1):
                    if (r, c) != (m.min_row, m.min_col):
                        sh.merge_child.add((r, c))
        pa = ws.print_area
        if isinstance(pa, list):
            pa = pa[0] if pa else None
        if pa:
            from openpyxl.utils import range_boundaries
            try:
                sh.area = range_boundaries(pa.split("!")[-1].replace("$", ""))
            except Exception:
                sh.area = None
        # ws._cells is openpyxl's sparse cell dict; iterating it avoids walking A1:XFD2000 on the
        # sheets whose dimension is the whole grid. ponytail: private attribute, stable since 2.x.
        for (r, c), oc in ws._cells.items():
            v = oc.value
            if v is None:
                continue
            cell = Cell()
            if isinstance(v, str) and v.startswith("="):
                cell.formula = v
                cell.lo = wv._cells[(r, c)].value if (r, c) in wv._cells else None
            else:
                cell.lo = v
            cell.v = cell.lo
            cell.fmt = oc.number_format or "General"
            f = oc.font
            cell.bold = bool(f and f.b); cell.italic = bool(f and f.i)
            a = oc.alignment
            if a:
                cell.align = a.horizontal; cell.indent = int(a.indent or 0)
            sh.cells[(r, c)] = cell
        book.sheets[sh.name] = sh
    if ext == ".xlsb":
        _overlay_xlsb(book, path)
    else:
        for sh in book.sheets.values():
            for (r, c), cell in sh.cells.items():
                if isinstance(cell.v, str) and ERR_RE.match(cell.v):
                    book.errors.append((sh.ref(r, c), cell.v))
    return book


BUILTIN_FMT = {0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%", 11: "0.00E+00",
               14: "dd-mm-yyyy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 22: "dd-mm-yyyy h:mm",
               37: "#,##0 ;(#,##0)", 38: "#,##0 ;(#,##0)", 39: "#,##0.00;(#,##0.00)", 40: "#,##0.00;(#,##0.00)",
               41: '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)', 42: '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)',
               43: '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)',
               44: '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)', 49: "@"}


def _biff(data):
    """Walk BIFF12 records: yields (record id, payload)."""
    i, n = 0, len(data)
    while i < n:
        rid = 0
        for k in range(4):
            b = data[i]; i += 1; rid += b << (8 * k)
            if not b & 0x80:
                break
        ln = 0
        for k in range(4):
            b = data[i]; i += 1; ln += (b & 0x7F) << (7 * k)
            if not b & 0x80:
                break
        yield rid, data[i:i + ln]
        i += ln


def _xlsb_styles(path):
    """xf index -> (number format, bold, italic), read straight from xl/styles.bin. LibreOffice's
    conversion rewrites some custom formats (dates especially), so Excel's own are used."""
    import struct, zipfile
    with zipfile.ZipFile(path) as z:
        data = z.read("xl/styles.bin")
    fmts, fonts, xfs, inxf = dict(BUILTIN_FMT), [], [], False
    for rid, d in _biff(data):
        if rid == 0x2C:
            n = struct.unpack_from("<I", d, 2)[0]
            fmts[struct.unpack_from("<H", d, 0)[0]] = d[6:6 + 2 * n].decode("utf-16-le")
        elif rid == 0x2B:
            grbit, bls = struct.unpack_from("<HH", d, 2)
            fonts.append((bls >= 600, bool(grbit & 0x02)))
        elif rid == 0x04E9:
            inxf = True
        elif rid == 0x04EA:
            inxf = False
        elif rid == 0x2F and inxf:
            _, ifmt, ifont = struct.unpack_from("<HHH", d, 0)
            bold, ital = fonts[ifont] if ifont < len(fonts) else (False, False)
            xfs.append((fmts.get(ifmt, "General"), bold, ital))
    return xfs


def _overlay_xlsb(book, path):
    """Excel's own cached values, number formats and fonts are authoritative; LibreOffice's values
    are kept only for comparison."""
    from pyxlsb import open_workbook, biff12
    xfs = _xlsb_styles(path)
    with open_workbook(str(path)) as wb:
        for name in wb.sheets:
            sh = book.sheets.get(name)
            if sh is None:
                continue
            seen = set()
            ws = wb.get_sheet(name)
            # ponytail: walks pyxlsb's record reader directly (private attrs) because Worksheet.rows()
            # drops the style index; pinned to pyxlsb 1.0.x in requirements.txt.
            ws._reader.seek(ws._data_offset)
            r = -1
            for rid, rec in ws._reader:
                if rid == biff12.ROW:
                    r = rec.r
                    continue
                if rid == biff12.SHEETDATA_END:
                    break
                if not (biff12.BLANK <= rid <= biff12.FORMULA_BOOLERR):
                    continue
                key = (r + 1, rec.c + 1)
                cell = sh.cells.get(key)
                if cell is None:
                    continue
                xv = rec.v
                if rid == biff12.STRING:
                    xv = wb.stringtable[xv]
                xf = (rec.style or 0) & 0xFFFFFF
                if xf < len(xfs):
                    cell.fmt, cell.bold, cell.italic = xfs[xf]
                if xv is None:
                    continue
                seen.add(key)
                is_err = rid in (biff12.BOOLERR, biff12.FORMULA_BOOLERR)
                if is_err:
                    xv = XLSB_ERR.get(xv, "#ERR")
                    book.errors.append((sh.ref(*key), xv))
                    cell.v = xv
                    continue
                lo = cell.lo
                if _is_num(xv):
                    cell.v = xv
                    if isinstance(lo, (datetime.datetime, datetime.date, datetime.time)):
                        continue
                    if cell.formula and (not _is_num(lo) or abs(lo - xv) > max(0.005, 1e-9 * abs(xv))):
                        book.diffs.append((sh.ref(*key), xv, lo))
                elif isinstance(xv, str):
                    cell.v = xv
                    if cell.formula and isinstance(lo, str) and " ".join(lo.split()) != " ".join(xv.split()):
                        book.diffs.append((sh.ref(*key), xv, lo))
                else:
                    cell.v = xv
            for key, cell in sh.cells.items():
                if cell.formula and key not in seen and cell.lo not in (None, ""):
                    book.nocache.append(sh.ref(*key))
                    if isinstance(cell.lo, str) and ERR_RE.match(cell.lo):
                        cell.v = None


# ---------------------------------------------------------------- Master

MASTER_LABELS = {
    "entity": ["Name of Entity"], "cin": ["CIN"], "address": ["Address (Optional)", "Address"],
    "round": ["Round off Amount in"], "round2": ["Round to 2 Decimal Places"],
    "cfs": ["Cash Flow Applicable"], "notes2_vertical": ["Notes 2 (Vertical Format)"],
    "policies": ["Print Accounting Policies"], "face_print": ["Face Printing"],
    "firm": ["Name of Firm"], "frn": ["Firm Registration No"], "type": ["Type of Financials"],
}


def read_master(book):
    """Label -> value pairs found on Master by text, never by fixed cell address."""
    sh = book.sheets.get("Master") or book.sheets.get("Master File")
    out = {"version": None, "status": []}
    if sh is None:
        return out
    rows = {}
    for (r, c), cell in sh.cells.items():
        rows.setdefault(r, []).append((c, cell.v))
    for r in rows:
        rows[r].sort()
    for r, cells in sorted(rows.items()):
        for i, (c, v) in enumerate(cells):
            if not isinstance(v, str):
                continue
            t = v.strip()
            m = re.search(r"Version:?\s*([\d.]+)", t)
            if m and out["version"] is None:
                out["version"] = m.group(1)
            nxt = next((w for cc, w in cells[i + 1:] if cc <= c + 3 and w not in (None, "")), None)
            for key, labels in MASTER_LABELS.items():
                if t in labels and key not in out and nxt is not None:
                    out[key] = nxt
            if t in ("Financial Grouping", "Regrouping (-ve Balance)", "CFS Grouping", "FAR Details",
                     "Inventories Details", "Prepare Notes", "Other Checks") and isinstance(nxt, str):
                if (t, nxt) not in out["status"] and not t == nxt:
                    out["status"].append((t, nxt))
    return out
