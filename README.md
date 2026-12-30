# bhprint

Prints a finalised Black Horse "Sch 3 Automation Tool" workbook (versions 1.1.2 to 1.1.4 tested) as a
financial statement pack: self-contained HTML, a WeasyPrint PDF, a Word file, an Excel checking
copy, a validation summary and a source map. One command per client file, or one button in the
staff screen.

## For staff: the one-button screen

Double-click `Black Horse Print.command` (Mac) or `Black Horse Print.bat` (Windows). A page opens
in the browser.

1. Drop the final utility `.xlsb` on the box, or click it and choose the file. The folder the pack
   will be saved in is shown and can be changed (default `Documents/Black Horse Print/<company>/`).
2. Choose rupees, thousands or lakhs, which files to create, and whether it is a draft. If the
   workbook is already rounded by the utility the units are greyed out and the page says why.
3. Press **Create print pack**. The checks and buttons to open each file appear below, followed by
   a preview of every page of the PDF as it was just created: page images in a column, "Page n of
   N" and the statement name under each, buttons to jump to the balance sheet, profit and loss,
   cash flow and first notes page, and a click on a page to see it larger. A draft says so above
   the preview. The preview is drawn on this computer from the PDF file itself, so it needs no
   PDF viewer in the browser and no internet, and it is redrawn on every run.

If a check fails the page lists the failed checks with their figures and offers **Create as
DRAFT**. **Edit print settings** opens the settings workbook in Excel; save it there and press
**Re-create**. Figures can only be changed in the utility workbook.

The page is served from the same computer (address 127.0.0.1), makes no request to the internet,
and the dropped workbook is copied to a working folder (`.cache/ui/`) and never changed. The
program stops by itself a few seconds after the page is closed. It runs the same code as the
command below.

## Install (once)

```
cd ~/blackhorse-print
/opt/homebrew/bin/python3.12 -m venv .venv
.venv/bin/pip install -r requirements.txt
```

Also needed on the machine: LibreOffice (`soffice`) and, for `--pages` only, Poppler (`pdftoppm`).
LibreOffice converts a private copy of the workbook to read its structure, converts the Word file
for the page check and recalculates and prints the Excel statements workbook. The original workbook is never opened
for writing.

### Windows setup (not tested: written from the WeasyPrint documentation)

Easiest: double-click `Set up (run once).bat`, which does the steps below with winget. By hand, in this order:

1. Python 3.12 or 3.13 from python.org (tick "Add python.exe to PATH").
2. LibreOffice, default options (the tool looks in `C:\Program Files\LibreOffice\program`).
3. The Pango libraries WeasyPrint needs: install MSYS2 from msys2.org with default options, open
   its "MSYS2" shell, run `pacman -S mingw-w64-x86_64-pango`, close the shell.
4. In a Command Prompt, in the tool's folder:
   ```
   py -3 -m venv .venv
   .venv\Scripts\python -m pip install weasyprint==70.0 pyxlsb==1.0.11 openpyxl==3.1.5 python-docx==1.2.0 pymupdf fonttools pillow
   ```
5. Check: `.venv\Scripts\python -m weasyprint --info` must print version details and no error.
   If it says a library cannot be loaded, set the environment variable
   `WEASYPRINT_DLL_DIRECTORIES` to `C:\msys64\mingw64\bin` and try again.
6. Check the tool: `.venv\Scripts\python bhprint.py --selftest` must end with "all checks passed".
7. Double-click `Black Horse Print.bat`.

`requirements.txt` is the exact package list of the Mac this was built on; on Windows use the
shorter list in step 4.

## Use

```
.venv/bin/python bhprint.py "<client>/Final BS.xlsb" --out "<folder>"
```

| Flag | Effect |
|---|---|
| `--units rupees\|thousands\|lakhs` | Presentation of rupee amounts. Default: exactly as the utility shows them. |
| `--decimals N` | Decimals for thousands / lakhs. Default 2. |
| `--out DIR` | Output folder. Default `./bhprint_out`. |
| `--draft` | Produce the pack marked DRAFT even when a financial check fails. |
| `--no-docx` | Skip the Word file. |
| `--no-xlsx` | Skip the Excel statements workbook. |
| `--settings PATH` | Print settings workbook to use. Default `<Entity>_print_settings.xlsx` in the output folder. |
| `--force` | Overwrite a Word file that was edited after the tool last wrote it. |
| `--pages` | Also write every PDF page as a PNG in `DIR/pages` for the visual inspection. |
| `--keep-nil-rows` | Print all-nil rows of wide schedules and nil cash flow lines instead of leaving them out. |
| `--selftest` | Run the built-in self-check. |

Files are named `<Entity>_<period>_<units>[_DRAFT]` with `.html`, `.pdf`, `.docx`, `_statements.xlsx`,
`_validation.md` and `_source_map.json`, plus `<Entity>_print_settings.xlsx`.

Exit codes: 0 pack produced and clean; 1 a financial check failed and `--draft` was not given (only
the validation summary is written); 2 wrong input or a units request that cannot be honoured; 3 a
statement cannot fit one page, or a layout / text-comparison / checking-copy problem was found;
4 WeasyPrint missing.

## Print settings file

The first run for a client writes `<Entity>_print_settings.xlsx` beside the outputs. Later runs
read it. It lists every printed line (statement lines, note lines, headings, paragraphs, signature
cells) with columns to edit:

| Column | Effect |
|---|---|
| Label as printed | The wording. The line still shows the figure of the same source cell. |
| Show | `No` hides the line. |
| Order | Blank keeps the workbook order. A number moves the line within its own table; lines sort by it against the `Position` numbers (10, 20, 30 ...). Headings and paragraphs are not moved. |
| Indent | Indent level of the label. |
| Bold | Yes / No. Headings stay bold. |
| Page break before | Starts a new page at that line. Notes only; each statement stays on one page. |

The `Pack` sheet holds the statement type-size step, the four margins, the least width of the
amount columns, and the decimals for thousands and lakhs.

The file holds no amounts and none are read from it. A line is identified by the cell it comes
from (the `Key` column), so no edit can change a figure or which cell feeds a line. A hidden line
that carries an amount is listed in the validation summary, and the totals it belongs to do not
change. When the workbook gains or loses lines the tool keeps the edits for lines that still
exist, adds new lines at their place with default formatting, drops the lost ones and lists both
in the summary.

## Excel statements workbook

`<Entity>_<period>_<units>_statements.xlsx` is the whole pack as a workbook a client can review
and print. Sheets `BS`, `P&L` and `CFS` each print on one A4 portrait page. Sheet `Notes` holds the
accounting policies, every note and schedule and the signature blocks, in the PDF's order and
column layout. The first sheet says what the file is: it reproduces the print pack for review and
printing, figures are changed only in the utility, and the signed version is the PDF.

Print set-up on every statement and notes sheet: A4 portrait, the PDF's margins, fit to one page
wide, print area set, gridlines off, entity name and "Page n of N" in the footer, DRAFT in the
header of a draft. Statements are fitted to one page high. In the notes the page breaks are placed
by the tool so that a heading stays with its table, a total stays with its lines and a signature
block is not split; a table that runs over a page gets its header again after the break, and the
entity and notes title repeat at the top of each page. A table too wide for portrait is stacked in
parts as in the PDF, so no sheet needs landscape. Amounts show Indian digit grouping, brackets for
negatives and a dash for nil.

The formulas stay. A total that the utility adds from printed lines is written as that sum. A
statement figure that agrees with one note figure is a link to it. The `Checks` sheet holds every
tie-out as a formula with its difference and "Agrees", "Within rounding" or "DIFFERENCE"; it is a
working sheet and is left out when the set is printed. Amounts keep full precision and are
displayed rounded.

After writing it the tool reads the file back and proves three things, each reported in the
summary and each giving exit 3 if it fails:

- Complete: every text line and every figure of the pack is in the sheets, and every numbered note
  is in the Notes sheet.
- Correct: after a recalculation through LibreOffice no formula shows an error and every figure
  equals the printed one.
- Printable: the workbook is converted to PDF through LibreOffice (kept in `excel_check/`); each
  statement must take exactly one page, no cell may print as `####`, and every figure must be
  legible in that print.

LibreOffice is the renderer used for that last check. Excel can paginate the notes slightly
differently, which is why the breaks are explicit, the sheets are fitted to the page width and
about six per cent of each page is kept free. It has not been printed from Excel itself yet.

## Nothing dropped unseen

Each run lists every row of the utility's statement, policy and note sheets that carries text or an
amount inside its print area and shows that it is in the pack. Rows that are deliberately not
printed are counted by reason (hidden by the utility, nil rows, the repeated sheet titles, the
utility's continuation rows, headers of tables with no rows), and the visible ones that carry text
are listed one by one. A row left out with no stated reason gives exit 3.

## Word overwrite guard

The tool records when it last wrote each Word file (`.bhprint_runs.json` in the output folder). If
a `.docx` of the same name is newer than that, or was not written by the tool, it is left alone and
the fresh file is written as `<name>_new.docx`; the run and the summary say so. `--force` overwrites.

## What prints

- Balance sheet, statement of profit and loss and cash flow statement, one A4 portrait page each.
  The cash flow statement is left out when Master says "Cash Flow Applicable" = No. It is never
  constructed.
- Policies, then the notes sheets in the utility's order (Notes 1, Notes 2 fixed assets, Notes 3,
  additional disclosures), flowing on from one another. Annexures, Tax, ITR and working sheets are
  not printed.
- Of each sheet pair (`Notes_1`/`Notes-1`, `Notes_2`/`Notes-2`/`Notes2`, `Notes_3`/`Notes-3`,
  `A_Disc`/`A-Disc`) the one the utility leaves visible prints; `Notes2` prints when Master
  "Notes 2 (Vertical Format)" is Yes. The summary names the sheet chosen and why.
- A row prints if the utility left it visible inside the sheet's print area. Hidden rows are not
  printed; those holding non-zero amounts are listed in the summary. Three narrow exceptions, each
  counted in the summary: visible rows with no caption and only nil amounts; all-nil rows in
  schedules of five or more amount columns; and nil cash flow lines when Master "Face Printing" is
  "Without Zero balance on Face". `--keep-nil-rows` switches the last two off.
- The utility's own page-continuation rows ("Total continued", "Total continued from previous page",
  "Continued to next page", "Continued from previous page" and the heading it repeats) are not printed; the table runs on under a repeated header.
- A header row that only repeats the texts of the header row above it (the utility keeps a second
  copy of the capital work-in-progress ageing header) prints once.
- In the signature block the last signatory is set at the right edge, with the place and date
  under it, on every statement and in the notes.
- Text repairs, each listed in the summary: "year ended As at 31-March-2026" in the cash flow
  title prints as "year ended 31-March-2026"; a blank sign date that the utility shows as
  "Date: 00-January-1900" prints as "Date:".
- A caption that links to an empty cell, which the utility shows as a lone 0 above an unused
  asset class in the fixed asset schedule, is left out and listed in the summary. An amount that
  is only binary residue of a sum that comes to zero (such as 1.4e-14) prints as nil.
- A nil amount sitting in a cell that the workbook formats as a date prints as nil, where Excel
  would show a date such as "30-Dec-99".
- The summary also names headings left visible with nothing under them and schedules that are
  visible twice. They print as they stand; hide them in the utility if they are not wanted.
- Columns are found from the print area and header text, never from fixed column letters.

## Units

Rounding is presentation only. Each figure is rounded on its own from the full-rupee value; a
total is the rounded source total and is never re-added. The summary lists every place where the
printed components do not add to the printed total. Share counts, percentages, ratios and
per-share figures are not scaled; the summary lists the cells treated that way.

If the workbook was already rounded by the utility (Master "Round off Amount in" is not "In Rs")
it prints as it stands. Asking for a different unit is refused: the tool scales only from full
rupees.

## Checks (in the validation summary)

| Check | Meaning |
|---|---|
| Total assets = total equity and liabilities | Both periods, on the balance sheet lines. |
| Subtotals and totals (formula sums) | Every printed cell that is a plain same-sheet sum is re-added from its components. |
| Profit and loss totals re-added | Total income, total expenses, profit before tax, profit after tax. |
| Profit vs reserves movement | Profit after tax against the reserves note line. |
| Cash flow reconciles | Opening + movement = closing; the three activities add to the movement; opening = last year's closing; closing = components; cash per reconciliation = balance sheet. |
| Statement figures vs notes | Per note reference and per period: the statement amounts against the note total, or failing that each statement line against a figure of the same period inside the note. A miss names both cells and the difference. |
| Ageing schedules | The total of every ageing schedule (trade receivables, trade payables, capital work-in-progress, intangibles under development) against the total of its note and the balance sheet line, for the period the schedule is headed with. |
| Note numbers and cross-references | Sequence, duplicates, references to notes that do not exist, the "1-n" range. |
| Dates, units, period labels | The same two period ends and one units caption throughout. |
| Formula errors | Any `#REF!`, `#DIV/0!` etc. in a printed cell fails; it prints as the error, never as zero. |
| Excel cache vs LibreOffice | Printed cells whose cached value differs from a recalculation of the working copy. |
| Hidden rows, status flags | Information: hidden rows with amounts; the utility's own Master status. |

PASS, FAIL, WARN, INFO or NOT PERFORMED. A check that could not be done says so. Any FAIL stops
the run unless `--draft` is given.

Figures are compared in rupees on the stored values, whatever the cells display. Under 50 paise is
the same figure. Up to Rs 5 is listed as "within rounding" with both figures and does not fail.
More than that fails. Where the utility has itself rounded a stored value (a workbook set to
thousands or lakhs on Master), that cell is compared at the unit it was rounded to.

A printed total that includes a hidden row is listed as a warning only when the hidden amount is
printed nowhere: a hidden subtotal of printed rows, a hidden helper cell outside the print area and
a hidden cell that repeats a figure from another sheet are not counted.

After the PDF is written: page size of every page, each statement on exactly one page, text
outside the margins, overlapping words, sparse pages, and every figure and caption of the model
looked up in the text extracted from the PDF. The Word file is converted with LibreOffice and
each statement is checked to be one page there too; if one spills the Word builder steps down the
density ladder and rebuilds.

## Fit and typography

Each statement steps through a ladder of presets (10.5 pt down to 9 pt, with tighter padding and
line height) and takes the first that gives exactly one page. If the tightest 9 pt preset still
runs over, the tool stops and says so. There is no shrink-to-fit scaling.

Font: Carlito, bundled in `fonts/` and embedded (as a subset) in the HTML and PDF, so output is the
same on another Mac. It is metric-compatible with Calibri, has tabular figures and the rupee sign.
The Word file names Calibri. Indian digit grouping, negatives in brackets, nil as an en dash,
blanks left blank; a non-zero amount that rounds to zero prints as 0.

Tables wider than a portrait page at 9 pt (the fixed asset schedule) are printed as stacked
parts, each repeating the asset name column.

## Known limits

- Company utility only. The non-corporate "BS Automation Tool" (BS(V)/P&L(V)/Partners) is refused.
- Which cells are rupee amounts is decided from the formula (division by the sheet's rounding
  cell) and otherwise from captions such as "No. of shares", "%", "per share". Check the
  "Figures left unscaled" list when printing in thousands or lakhs.
- Number formats and fonts are read from the .xlsb itself; merges, hidden rows, print areas and
  formulas come from the LibreOffice conversion.
- The Word page check uses LibreOffice's layout. Word itself can break a page a line earlier.
- Windows has not been tested. The setup steps above follow the WeasyPrint documentation.
- In the Word file a page break set on a table line relies on Word's "page break before" on the
  first cell of that row.
- The tool cannot look at pages. Use `--pages` and look at each PNG before a pack goes out.
- A conversion is cached in `.cache/` by file content; delete the folder to clear it.

## Self-check

```
.venv/bin/python bhprint.py --selftest
```

Covers number formatting, rounding with the totals rule, the rupee tolerance, the statement-to-note
and ageing checks, the print settings file (relabel, hide, order, bold, lines gained and lost), the
Word overwrite guard, the Excel statements workbook (written, recalculated, read back, printed to one page) and the one-page fit
ladder. Synthetic data only.
