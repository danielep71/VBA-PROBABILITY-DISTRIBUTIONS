# Anatomy of a demo worksheet

One page of the demo workbook (`Probability-Distributions-Demo.xlsm`,
[examples/demo](../../examples/demo/README.md)) with its parts numbered: the
first printed page of the **Comparison** sheet, as desktop Excel computed it
with macros enabled.

![The Comparison sheet of the demo workbook with ten numbered parts. 1: the navigation bar, one button per sheet in five groups. 2: the editable inputs, the case normal survival at z = 8, the reference and report grades 12 and 6 and an optional =PY() value. 3: how to read the results. 4: the input status, OK with macros ENABLED. 5: Excel's formula =1-NORM.S.DIST(8,TRUE) and the library's =K_STATS_NormalStandard_Survival(8) with their values. 6: the mpmath reference at 50 digits, the SciPy code and its stored value. 7: each value graded against the reference, Excel 0 correct digits and wrong, the library 15.8 and SciPy 14.2. 8: the Excel build of the run and the provenance of the references. 9: a bar chart of the correct digits of Excel, the library and SciPy for every case. 10: the table of every case against the reference, with wrong grades in red.](../../assets/worksheet-anatomy.png)

*The Comparison sheet: Excel's own function, the library and SciPy on the
same input, each graded against a 50-digit mpmath reference.*
[Editable SVG](../../assets/worksheet-anatomy.svg) ·
[unaltered page](../../assets/worksheet-anatomy-source.png) ·
[record](../../assets/worksheet-anatomy.json)

**Documentation, not evidence.** The image shows what one Excel build displayed
on one run; it certifies no function. The accuracy evidence of the library is
described in [EXCEL_CERTIFICATION.md](../EXCEL_CERTIFICATION.md).

## The parts

| # | Part | What it shows |
| --- | --- | --- |
| 1 | Navigation | One button per sheet, in the groups Explore, Accuracy, Applications, Reference and Start. The Ribbon is part of Excel's window, not of a printed page, so it is not in the image. |
| 2 | Editable inputs | The yellow cells: the case, the reference grade (12 digits), the report grade (6 digits) and an optional value from an `=PY()` formula. |
| 3 | How to read it | What a grade means, and what the sheet needs: macros and Excel 365 or 2024. |
| 4 | Input status | `OK`, and Macros `ENABLED`: every value on the page was computed live. |
| 5 | Formulas and results | Excel's `=1-NORM.S.DIST(8,TRUE)` returns 0; the library's `=K_STATS_NormalStandard_Survival(8)` returns 6.220960574271780E-16. |
| 6 | Independent references | The mpmath value at 50 digits, the SciPy code `norm.sf(8)` and its stored value. |
| 7 | Graded against the reference | Excel: 0 correct digits, wrong. Library: 15.8 correct digits. SciPy: 14.2 correct digits. |
| 8 | Computed by and provenance | The Excel build of the run, and how each reference was produced. |
| 9 | Correct digits, every case | A bar chart of the correct digits of Excel, the library and SciPy for each case. |
| 10 | Every case against the reference | The reference and the three values of each case, their correct digits and their grades; wrong grades are red. |

The decimal commas on the page are the regional setting of the Excel runner.

## Where the image comes from

| Item | Value |
| --- | --- |
| Workflow run | Distribution Explorer, run 51302872510, `screenshots` input set |
| Workbook source commit | `bb9d98f` (`release/1.0.1`) |
| Workbook SHA-256 | `05C017AFB36B654125A552BFC1A49D89F39DD1FB638FDCD21D73A2D946716E93` |
| Excel | 16.0 build 20817, 64-bit |
| Rendering | the sheet exported as a PDF by Excel, page 1 rendered to PNG at 150 dpi by poppler |
| Record | [`assets/worksheet-anatomy.json`](../../assets/worksheet-anatomy.json): run, commit, workbook and PDF hashes, size and SHA-256 of the unaltered page |

The workbook is not byte-reproducible, so the image names the file it shows.
This build is not the file attached to a release: the released workbook carries
its own SHA-256 and acceptance record ([RELEASING.md](../../RELEASING.md#demo-workbook)).
The demo builder did not change between this commit and v1.0.1
(`f32e657`), so the released workbook has the same Comparison layout and default
case; #595 tracks clipped headers on this sheet.

The workbook was opened read-only and closed without saving; nothing passed
through the clipboard, so no window, user name, path or other workbook can
appear ([demo-screenshots.md](demo-screenshots.md)).

## How each claim is checked

`docs/visuals/generate_worksheet_anatomy.py` keeps, for each numbered part, the text
that must appear on the executed sheet. On import it extracts the text of the
sheet's PDF with `pdftotext` and refuses to write the record if any of the 25
strings is missing, so the legend cannot describe a cell the page does not
show.

## Reproduce

1. Run the **Distribution Explorer** workflow by hand on the branch to capture,
   with **screenshots** ticked. The job needs the Excel runner and takes about
   50 minutes.
2. Download its `demo-screenshots` and `explorer-workbook-and-evidence`
   artifacts and unpack each in its own folder.
3. From the repository root, with Python, `cairosvg` and poppler installed:

   ```text
   python docs/visuals/generate_worksheet_anatomy.py --import EVIDENCE_DIR --screenshots SHOTS_DIR --run RUN_ID --png
   ```

   It copies the Comparison page unaltered to `assets/worksheet-anatomy-source.png`,
   checks the legend against the sheet, writes `assets/worksheet-anatomy.json`, and
   renders `assets/worksheet-anatomy.svg` and `assets/worksheet-anatomy.png`.
4. Without a new run, `python docs/visuals/generate_worksheet_anatomy.py --png`
   renders the two images again from the committed page, and `--check` fails if
   the SVG is stale.

If a new page has another size or layout, the boxes in the script must be
placed again: the script refuses a page that is not 1754 × 1241 pixels.
