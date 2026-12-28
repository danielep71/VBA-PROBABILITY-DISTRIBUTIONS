# Demo workbook

How to download and verify the released demo workbook, and how it is built.

## Download

From v1.0.1 the demo workbook is an asset of each GitHub Release:

```text
https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/releases/download/vX.Y.Z/Probability-Distributions-Demo.xlsm
```

The release notes give its SHA-256 and the run that built it, and the
acceptance record of that exact file is in [reference/](reference/). The file
is built from the tag, checked on the Excel runner and by a person at desktop
Excel before it is attached ([RELEASING.md](../../RELEASING.md#demo-workbook)).
A workbook built from any other commit, such as a workflow artifact, is a test
build, not a release. Only 64-bit Excel 16.0 has been tested.

## Shell builder

The shell of #253: the page, the navigation bar, the Ribbon and the sheet map
that the demo workbook keeps. `tools/demobuild/build_demo.py` builds this shell
alone, with placeholder sheets. It is not a release asset. The demo workbook
itself, with the eight thematic sheets (#254–#261) and Home and README written
at build time, is built from `src/workbook/PROBDIST_Template.xlsx` as
[EXPLORER.md](EXPLORER.md) describes. Its Ribbon is documented in
[RIBBON.md](RIBBON.md). No library kernel is changed.

## Maintainer-supplied baseline

On 2026-11-17 the maintainer supplied `Probability-Distributions-Demo.xlsm`
and selected it as the baseline. A fresh build at commit
`2da91db696da6fa45509eeb5ed21ee1385d5886e` is byte-identical to that file.
The exact digest and comparison record are in
[reference/user-workbook.json](reference/user-workbook.json).

Preserve this workbook's presentation, sheet structure and navigation when
adding the thematic examples. The supplied file is already represented by
the committed sources; no binary replacement or reverse-engineered override
is needed. The runtime checks were completed later (see the acceptance records
in [reference/](reference/)).

## Build

From the repository root, with Python 3.11 or later:

```sh
python tools/demobuild/build_demo.py
python -m unittest discover -s tests -p test_demo_shell.py -v
```

The `Demo shell package` workflow uploads a `demo-shell-unverified` artifact
on pull requests affecting the shell. Download it for the desktop acceptance
checklist below; a successful package job does not certify Excel behavior.

The builder writes `test-results/demo/Probability-Distributions-Demo.xlsm`,
its SHA-256 manifest and the generated RibbonX source there. Outputs are
ignored. It uses the existing MS-OVBA/MS-CFB writer, without Office automation,
external dependencies or p-code. The package acceptance test executes an
embedded library function in Excel; #110's certified CI-workbook execution is
separate work.

`examples/demo/sheets.json` is the single map of sections, tab names, document
CodeNames, tooltips and issues. The Go to menu of the Ribbon, the navigation
bar of every sheet, the table of links on Home and the defined names of the
link targets are all written from it. The workbook embeds the current
production modules plus `src/workbook/M_STATS_PROBDIST_DEMO.bas`. README, the last sheet,
shows the source commit and the library version. The manifest is an inventory,
not certification.

## Reference: the workbook template

The demo takes the presentation of a workbook template by the same author.
The parts inspected were
the template workbook, its Ribbon definition and callbacks, its navigation bar
and its sheet-style contract. The demo takes these from it:

| Element | In the demo |
| --- | --- |
| Style table and theme | The template's own `xl/styles.xml` and `xl/theme/theme1.xml`, kept in `reference/` and written unchanged. |
| Page | Black band with the project name, blue band with the sheet title, subtitle, section headings and bordered two-column tables: the template's cell styles, row heights and column widths. Rows 1 to 3 and column A frozen, no gridlines, landscape print setup. |
| Navigation bar | Column A of every sheet: linked shapes in the sections of the Go to menu, the first section after Start in the frozen rows, the others below with Start last. The current sheet is highlighted and not linked; each button has a strip in its sheet's tab colour; the shapes are not printed. Same sizes, colours and shape names (`NavBarTop`, `NavBar`). |
| Ribbon | One tab with a keytip; a Navigate group with a Go to split button (the button opens Home, the menu lists every sheet under section separators, with tooltips) and the Navigation bar toggle. Callbacks named as in the template: `RibbonOnLoad`, `RibbonAction`, `RibbonGoTo`, `RibbonGetEnabled`, `RibbonToggle`, `RibbonGetPressed`, with `RibbonSheet` mapping an entry to a CodeName. |
| Home | First tab, last entry of the bar. Three tables: what the workbook shows, how to use it, and a link to every sheet with its section. |
| Tab names and colours | Plain names without numbers; one colour per role, as the template's sheet-style contract gives them. |
| Protection | Every sheet protected without a password, only the plan inputs unlocked, formulas visible; workbook structure locked ([#600](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/issues/600)). The v1.0.1 workbook protects only Home and README. |
| Saving | The workbook is always saved with the bar shown (`Workbook_BeforeSave`, `Workbook_AfterSave`). |

Not taken, because the demo has nothing for them yet: the Calculation split
button with its menu, CSV import, evidence export, the Status labels, and the
stored Ribbon pointer that lets the template refresh its tab after a reset of
the VBA state. After such a reset the demo's Navigation bar toggle keeps
working, but its pressed state is refreshed only when the workbook is reopened.

The old `examples/STATS-Distributions demo.xlsm` was removed intentionally by
commit `6d919e97765b79085bfb6b2ffb23d0a8b753127f` for v1.0.0: its embedded VBA
was not checked against the released modules. The new shell replaces that
entry point rather than restoring uncertified embedded code.

## Controls and ownership

- **Go to:** `RibbonGoTo` activates a sheet of this workbook by CodeName. A
  missing target produces a clear message.
- **Recalculate:** `RibbonAction` calls `RecalculateWorkbook`: worksheet
  calculation in ThisWorkbook only.
- **Reset inputs:** in the shell built by `build_demo.py`, disabled through
  `RibbonGetEnabled`: the shell has no inputs. In the demo workbook built by
  `explorer_build.py`, it resets the inputs of the active sheet after a
  confirmation, and is disabled on Home and README. [RIBBON.md](RIBBON.md)
  documents every control of that workbook's Ribbon.
- **Navigation bar:** `RibbonToggle` hides or shows column A and the two shape
  groups on every sheet, for the session. The state is read from the workbook
  (column A of the first sheet), not from a variable.
- The module keeps the Ribbon object and one flag for a save in progress.
  Screen updating and the Saved flag are put back on success and on failure.
  No timer or shortcut is set.
- Sheets are protected against unintended edits, without a password, and the
  structure is locked so that tabs cannot be renamed under the links. This is
  an editing aid, not a security boundary. In the shell every sheet is protected
  and all cells are locked. From v1.0.2 every sheet of the demo workbook is
  protected, and only the inputs of the sheet plans are unlocked (#600); the
  v1.0.1 workbook protects only Home and README. The protection is saved in the
  file, so it holds with macros disabled. With macros enabled, `Workbook_Open`
  protects the sheets again for the user interface only, which Excel does not
  save: the workbook's own macros keep their cells current, and typing over,
  deleting or pasting over a formula shows Excel's protected-sheet message.
- The links of the bar and of Home target defined names (`nav_<CodeName>`), so
  they work with macros disabled.

## Desktop Excel acceptance

Record the exact commit, workbook digest, Excel build and Office bitness.

1. Open without repair messages and compile the embedded project.
2. Exercise Recalculate, every Go to entry and every link of the bar and of Home.
3. Press Navigation bar: column A and the bar disappear on every sheet; press
   again: they return. Hide the bar, save, close and reopen: the bar is shown.
4. Open a second workbook and confirm all actions stay in the demo.
5. Open with macros disabled: the bar and the Home links must remain usable.
6. Save, close and reopen: verify RibbonX, links and protection persist.
7. Inspect every sheet at normal zoom and print preview for clipped text; the
   bar must not print.
8. Record tested environments only; do not infer 32-bit compatibility.

The automated test covers opening, embedded VBA execution, mapped targets,
navigation visibility, two-workbook isolation, save events, every Home
hyperlink with macros disabled and the same links after a tab is renamed.

On the self-hosted Excel runner, `ci/Test-ExplorerUI.ps1` also covers the
Ribbon controls, the Explorer reset dialog, the renamed tab and the message for
a missing sheet. `ci/Test-DemoBarAndPrint.ps1` and the `print-pages` job cover
the reset dialog of every other sheet, every navigation-bar button, the print
areas and every sheet as Excel prints it, with the bar not printed.
`ci/Test-ProtectionUI.ps1` checks the protection of the eight thematic sheets
as a user meets it (#600): with macros disabled, writing, clearing, deleting
and pasting over a formula or a spilled result are refused; with macros
enabled, a key typed or Delete pressed on a formula, and the Ribbon's Paste
over it, are refused with Excel's protected-sheet message, without global
keyboard or mouse input; the Probabilities grid grows and shrinks under
protection. `ci/Test-HandlerErrors.ps1` checks that an error in an input
handler leaves every sheet protected.

One check still needs a person at desktop Excel, because automation follows the
same targets without moving the mouse: a look at every sheet and physical
clicks on the Ribbon controls, the bar buttons and the Home links. It is
recorded in the acceptance record, not inferred from the automated runs.
`tools/demobuild/Record-DesktopAcceptance.ps1 -RunId <run>` guides it: it
fetches the workbook of an Explorer run, checks its digest, opens it, reads
the Excel version and bitness, asks one question per check, confirms that the
file was not saved and writes the answers as JSON. Besides the clicks and the
look at every sheet, it asks for a single demo tab, a Ribbon click with a
second workbook open, the protected and editable cells of each thematic sheet, the stored Python
column and a side-by-side look with the template. A check not done is
recorded as `SKIPPED` with its reason and the status reads `PASS_WITH_SKIPS`,
never `PASS`. The acceptance of
2026-12-13, automated and manual on the same workbook, is
[reference/excel-acceptance-2026-12-13.json](reference/excel-acceptance-2026-12-13.json).

The eight thematic sheets (#254–#261) are built and tested one by one. The
integrated acceptance of the whole workbook (#262), of 2026-12-20, is
[reference/excel-acceptance-2026-12-20.json](reference/excel-acceptance-2026-12-20.json):
the fourteen reports of the runner, the delivery check and the thirteen manual
checks, all PASS on the workbook with SHA-256 `10E6522D…D8B6`, in 64-bit
Excel 16.0 only. The release file of v1.0.1, built from the tag, has its own
record, [reference/excel-acceptance-2026-12-25.json](reference/excel-acceptance-2026-12-25.json):
the same reports, delivery check and manual checks on the workbook with SHA-256
`E6FF15AC…3C5E`, recorded as PASS, with one known layout issue (#595). One manual
item, typing over a formula cell of the Explorer sheet, is now marked
`NOT_VERIFIED`: that sheet is not protected (#600). The sheet protection of #600
has its own record, of 2026-12-28, on the release candidate of v1.0.2,
[reference/excel-acceptance-2026-12-28.json](reference/excel-acceptance-2026-12-28.json):
the runner reports with the native protection test, the delivery check and
twenty manual checks, one protection result for each thematic sheet, all PASS
on the workbook with SHA-256 `FECAF560…39E9`, in 64-bit Excel 16.0 only.
The documentation screenshots are described in
[Documentation screenshots](#documentation-screenshots).

## Visual review

The package was rendered to PDF with LibreOffice and compared, sheet by sheet,
with the same rendering of the template. This verifies a rendered preview, not
the desktop Excel Ribbon, the toggle or the save cycle.

## Excel-open check

Every sheet and drawing is written as plain Open XML, with no optional
revision or compatibility metadata of its own; the template's style table
keeps its `mc:Ignorable` list, whose prefixes it declares. Package tests check
namespace-valued compatibility attributes in every part. The `excel-open` job
opens the XLSM with macros disabled, saves a copy, and reopens it using desktop
Excel. The evidence records Excel version/build and input hash. This open test
alone does not validate Ribbon callbacks or numerical execution; the functional
phase below additionally exercises the embedded VBA.

## Automated functional acceptance

The runner records Excel's executable architecture from its PE header, rather
than inferring Office bitness from PowerShell. After the native save cycle it
also follows every Home table hyperlink through Excel's `Hyperlink.Follow`
with macros disabled, then repeats after renaming Explorer in the read-only
in-memory workbook. These assertions check actual hyperlink destinations;
they do not certify physical mouse clicks, shape links or Ribbon callbacks.
The rename is discarded on close. Missing-sheet callback handling remains an
interactive check because it displays a modal message.

The Excel package test also executes an embedded library function, checks every
Ribbon destination and defined-name target against the sheet map, hides the
navigation groups while a second workbook is active, verifies protection and
state restoration, and exercises the workbook save events. Reopening with macros
disabled must show the navigation again. This checks the production routines
behind the controls; actual Ribbon clicks and interactive visual acceptance
remain distinct manual checks. The original artifact is tested in a disposable
runner directory and the input SHA-256 is retained in the report.

The required save check uses Excel's native `FileSave` command in a visible,
owned test instance, with the demo active. On Excel 16.0 build 20710 this path
passes the complete save/reopen check with the user-supplied VBA unchanged.
The observed comparison is retained in
[reference/excel-acceptance-2026-11-17.json](reference/excel-acceptance-2026-11-17.json).

The distinct headless `Workbook.Save` COM path did **not** pass: its save
callbacks ran, but navigation visibility/protection writes within them were
ignored and the saved file retained a hidden bar. This is a documented limit
of that automation path, not of the workbook a person saves in Excel; do not
infer support for it from the native Save result. It can be reproduced explicitly with `-SaveMode Com`; the diagnostic
still exits unsuccessfully on a failed assertion. The required workflow tests
the supported native Save interaction and does not suppress a failing result.

## Documentation screenshots

The Distribution Explorer workflow can also export every sheet of the
completed workbook for the documentation (#535). Run it by hand with the
`screenshots` input set; pull-request runs never export.

1. On the Excel runner, `ci/Export-DemoScreenshots.ps1` opens the checked
   workbook read-only, makes the navigation bar printable, fits each sheet to
   one page wide in landscape and exports it as a PDF, without document
   properties and ignoring saved print areas, so the bar in column A is on
   every page. Nothing is saved and nothing passes through the clipboard, so
   no window, user name, path or other workbook can appear.
2. A Linux job renders the PDFs to PNG with poppler (`pdftoppm`, 150 dpi),
   leaving out pages without text (formatted empty cells below a table), and
   writes `screenshots.json`: per sheet, its pages and pixel sizes and the
   number of blank pages left out, with the
   commit, the workbook hash and the Excel build they come from
   (`tools/demobuild/render_screenshots.py`).

The images are uploaded as the `demo-screenshots` artifact. They are
documentation, not evidence, and are not byte-reproducible: regenerate them
when the workbook changes.

The images chosen for the documentation, the first page of nine sheets, are the
`assets/demo-*.png` files, described in
[docs/visuals/demo-screenshots.md](../../docs/visuals/demo-screenshots.md);
`tools/demobuild/select_screenshots.py` takes them from the artifact.

The annotated anatomy of one sheet (#250), the first page of the Comparison
sheet with its parts numbered, is
[docs/visuals/worksheet-anatomy.md](../../docs/visuals/worksheet-anatomy.md):
`docs/visuals/generate_worksheet_anatomy.py` takes the page unaltered from the
`demo-screenshots` artifact and checks every legend claim against the text of
the sheet's PDF in `explorer-workbook-and-evidence`.
