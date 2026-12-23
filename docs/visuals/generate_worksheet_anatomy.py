#!/usr/bin/env python3
"""Render the annotated anatomy of a demo worksheet (#250).

The picture is a real page of the demo workbook: the first printed page of the
Comparison sheet, exported by desktop Excel in a Distribution Explorer run with
the `screenshots` input set and rendered to PNG by poppler. The page is kept
unaltered in assets/worksheet-anatomy-source.png; the SVG embeds it and draws
numbered boxes and a legend over it, and the PNG is rendered from the SVG.

Every legend claim is tied to text of the executed sheet: --import checks each
annotation's evidence strings against the text of the sheet's PDF before it
writes the record (assets/worksheet-anatomy.json).

    python docs/visuals/generate_worksheet_anatomy.py --import EVIDENCE_DIR --screenshots SHOTS_DIR --run RUN_ID
    python docs/visuals/generate_worksheet_anatomy.py [--png]
    python docs/visuals/generate_worksheet_anatomy.py --check
"""
import argparse
import base64
import hashlib
from html import escape
import json
from pathlib import Path
import shutil
import subprocess

ROOT = Path(__file__).resolve().parents[2]
SOURCE = ROOT / 'assets/worksheet-anatomy-source.png'
RECORD = ROOT / 'assets/worksheet-anatomy.json'
SVG = ROOT / 'assets/worksheet-anatomy.svg'
PNG = ROOT / 'assets/worksheet-anatomy.png'
SHEET = 'Comparison'
NAVY, BLUE, INK, AMBER, PAPER = '#0B2A5B', '#1F5AA6', '#2B3A4E', '#B45309', '#F0F5FB'
WIDTH, HEIGHT = 2600, 1580
SHOT_X, SHOT_Y = 40, 190
LEGEND_X = 1830

# number, box in source pixels (x0, y0, x1, y1), title, legend lines, evidence:
# strings that must occur in the text of the executed sheet's PDF.
ANNOTATIONS = (
    (1, (74, 84, 210, 412), 'Navigation',
     ('One button per sheet, in five groups.', 'The Ribbon is not on a printed page.'),
     ('EXPLORE', 'ACCURACY', 'APPLICATIONS', 'REFERENCE')),
    (2, (256, 200, 587, 340), 'Editable inputs',
     ('Yellow cells: the case, the two grade', 'thresholds and an optional =PY() value.'),
     ('Editable inputs', 'Reference grade from (digits)', 'Your =PY() value (optional)')),
    (3, (610, 200, 1064, 540), 'How to read it',
     ('What a grade means and what the sheet', 'needs: macros, Excel 365 or 2024.'),
     ('Read the results', 'Each value is graded against the mpmath reference only.')),
    (4, (256, 562, 587, 627), 'Input status',
     ('OK with macros ENABLED: every value', 'below was computed live.'),
     ('Input status', 'ENABLED')),
    (5, (256, 628, 1064, 724), 'Formulas and results',
     ("Excel's =1-NORM.S.DIST(8,TRUE) and the", 'library =K_STATS_NormalStandard_Survival(8).'),
     ('=1-NORM.S.DIST(8,TRUE)', '=K_STATS_NormalStandard_Survival(8)')),
    (6, (256, 725, 1064, 800), 'Independent references',
     ('mpmath at 50 digits; the SciPy code', 'and its stored value.'),
     ('Reference (mpmath, 50 digits)', 'from scipy.stats import norm; norm.sf(8)')),
    (7, (256, 801, 1064, 900), 'Graded against the reference',
     ('Excel: 0 correct digits, wrong. Library:', '15.8 digits. SciPy: 14.2 digits.'),
     ('0 correct digits, wrong', '15,8 correct digits', '14,2 correct digits')),
    (8, (256, 948, 1064, 1021), 'Computed by and provenance',
     ('The Excel build of this run and how', 'each reference was produced.'),
     ('Computed by', 'Provenance', 'mpmath at 50 significant digits')),
    (9, (1088, 200, 1654, 1021), 'Correct digits, every case',
     ('Excel, library and SciPy for each', 'case of the table below.'),
     ('Correct digits against the 50-digit reference',)),
    (10, (256, 1022, 1654, 1160), 'Every case against the reference',
     ('Reference, three values, digits and', 'grades; red cells are wrong.'),
     ('Every case against the reference', 'Reference', 'normal survival, z = 8')),
)


def sha256(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def png_size(path):
    data = Path(path).read_bytes()
    if data[:8] != b'\x89PNG\r\n\x1a\n':
        raise ValueError(f'{path} is not a PNG')
    return int.from_bytes(data[16:20], 'big'), int.from_bytes(data[20:24], 'big')


def check_evidence(text):
    flat = ' '.join(text.split())
    missing = [(n, s) for n, _, _, _, ev in ANNOTATIONS for s in ev if ' '.join(s.split()) not in flat]
    if missing:
        raise ValueError(f'annotation evidence not on the sheet: {missing}')


def import_run(evidence_dir, screenshots_dir, run):
    """Take the Comparison page from a run's artifacts, unaltered, and record it."""
    shots = json.loads((screenshots_dir / 'screenshots.json').read_text(encoding='utf-8'))
    sheet = next(s for s in shots['sheets'] if s['sheet'] == SHEET)
    exported = json.loads((evidence_dir / 'screenshots' / 'export-manifest.json').read_text(encoding='utf-8-sig'))
    pdf = evidence_dir / 'screenshots' / next(s['pdf'] for s in exported['sheets'] if s['sheet'] == SHEET)
    if exported['workbook_sha256'] != shots['workbook_sha256']:
        raise ValueError('the two artifacts name different workbooks')
    text = subprocess.run(['pdftotext', '-layout', '-f', '1', '-l', '1', str(pdf), '-'],
                          check=True, capture_output=True, text=True).stdout
    check_evidence(text)
    shutil.copyfile(screenshots_dir / sheet['pages'][0]['png'], SOURCE)
    width, height = png_size(SOURCE)
    record = {
        'source': 'demo-screenshots and explorer-workbook-and-evidence artifacts of the Distribution Explorer workflow',
        'run': run,
        'commit': shots['commit'],
        'workbook_sha256': shots['workbook_sha256'],
        'excel_version': shots['excel_version'],
        'excel_build': shots['excel_build'],
        'dpi': shots['dpi'],
        'sheet': SHEET,
        'page': 1,
        'sheet_pdf_sha256': sha256(pdf),
        'evidence_checked': sum(len(a[4]) for a in ANNOTATIONS),
        'source_png': {'file': SOURCE.name, 'width': width, 'height': height,
                       'bytes': SOURCE.stat().st_size, 'sha256': sha256(SOURCE)},
    }
    RECORD.write_text(json.dumps(record, indent=2) + '\n', encoding='utf-8')
    return record


def load_record():
    record = json.loads(RECORD.read_text(encoding='utf-8'))
    if sha256(SOURCE) != record['source_png']['sha256']:
        raise ValueError('assets/worksheet-anatomy-source.png does not match its record')
    return record


def build_svg(record):
    width, height = record['source_png']['width'], record['source_png']['height']
    if (width, height) != (1754, 1241):
        raise ValueError(f'unexpected page size {width}x{height}; re-place the boxes')
    image = base64.b64encode(SOURCE.read_bytes()).decode('ascii')
    out = [f'<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" '
           f'width="{WIDTH}" height="{HEIGHT}" viewBox="0 0 {WIDTH} {HEIGHT}" role="img" '
           f'aria-labelledby="title desc">',
           '<title id="title">Anatomy of a demo worksheet</title>',
           '<desc id="desc">The Comparison sheet of the demo workbook as desktop Excel computed it, '
           'with ten numbered parts: navigation, editable inputs, how to read it, input status, '
           'formulas and results, independent references, grades against the reference, provenance, '
           'the correct-digits chart and the table of every case.</desc>',
           f'<rect width="{WIDTH}" height="{HEIGHT}" fill="#FFFFFF"/>',
           '<g font-family="DejaVu Sans, Arial, sans-serif">']

    def text(x, y, s, size=20, color=INK, bold=False, anchor='start'):
        weight = 'bold' if bold else 'normal'
        out.append(f'<text x="{x}" y="{y}" font-size="{size}" fill="{color}" font-weight="{weight}" '
                   f'text-anchor="{anchor}">{escape(s)}</text>')

    def badge(cx, cy, n, r=21):
        out.append(f'<circle cx="{cx}" cy="{cy}" r="{r}" fill="{AMBER}" stroke="#FFFFFF" stroke-width="3"/>')
        text(cx, cy + 8, str(n), 22, '#FFFFFF', True, 'middle')

    text(40, 52, 'VBA PROBABILITY DISTRIBUTIONS', 20, BLUE, True)
    text(40, 104, 'Anatomy of a demo worksheet', 44, NAVY, True)
    text(40, 148, 'The Comparison sheet, first printed page, as desktop Excel computed it with macros '
         'enabled. Numbers mark the parts.', 23)
    out.append(f'<rect x="{SHOT_X - 2}" y="{SHOT_Y - 2}" width="{width + 4}" height="{height + 4}" '
               f'fill="none" stroke="#C9D6E8" stroke-width="2"/>')
    out.append(f'<image x="{SHOT_X}" y="{SHOT_Y}" width="{width}" height="{height}" '
               f'xlink:href="data:image/png;base64,{image}"/>')
    for n, (x0, y0, x1, y1), *_ in ANNOTATIONS:
        out.append(f'<rect x="{SHOT_X + x0}" y="{SHOT_Y + y0}" width="{x1 - x0}" height="{y1 - y0}" rx="6" '
                   f'fill="none" stroke="{AMBER}" stroke-width="4"/>')
        # Badges sit outside the box, left of its middle, so no label is covered;
        # the chart's badge goes in its empty top-right corner.
        if n == 9:
            badge(SHOT_X + x1 - 30, SHOT_Y + y0 + 30, n)
        else:
            badge(SHOT_X + x0 - 22, SHOT_Y + (y0 + y1) // 2, n)

    out.append(f'<rect x="{LEGEND_X}" y="{SHOT_Y}" width="{WIDTH - LEGEND_X - 40}" height="{height}" '
               f'rx="8" fill="{PAPER}"/>')
    step = (height - 40) / len(ANNOTATIONS)
    for i, (n, _, title, lines, _) in enumerate(ANNOTATIONS):
        y = SHOT_Y + 46 + i * step
        badge(LEGEND_X + 40, y - 7, n)
        text(LEGEND_X + 76, y, title, 22, NAVY, True)
        for j, line in enumerate(lines):
            text(LEGEND_X + 76, y + 30 + j * 26, line, 19)

    foot = SHOT_Y + height + 50
    text(40, foot, f"Workbook SHA-256 {record['workbook_sha256']}  •  Distribution Explorer run "
         f"{record['run']}  •  commit {record['commit'][:7]}  •  Excel {record['excel_version']} build "
         f"{record['excel_build']}, 64-bit", 19)
    text(40, foot + 32, 'Documentation, not evidence: the page shows one run. Decimal commas are the runner\u2019s '
         'regional setting. Reproduce it with docs/visuals/worksheet-anatomy.md.', 19)
    out.append('</g></svg>')
    return '\n'.join(out) + '\n'


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument('--import', dest='evidence', type=Path, help='unpacked explorer-workbook-and-evidence artifact')
    parser.add_argument('--screenshots', type=Path, help='unpacked demo-screenshots artifact')
    parser.add_argument('--run', type=int)
    parser.add_argument('--png', action='store_true', help='also render the PNG (needs cairosvg)')
    parser.add_argument('--check', action='store_true', help='fail if the SVG on disk is stale')
    args = parser.parse_args()
    if args.evidence:
        if not (args.screenshots and args.run):
            parser.error('--import needs --screenshots and --run')
        import_run(args.evidence, args.screenshots, args.run)
    record = load_record()
    svg = build_svg(record)
    if args.check:
        if SVG.read_text(encoding='utf-8') != svg:
            raise SystemExit('FAIL: assets/worksheet-anatomy.svg is stale; run the generator')
        print('PASS: worksheet anatomy SVG matches its source and record')
        return
    SVG.write_text(svg, encoding='utf-8')
    if args.png:
        import cairosvg
        PNG.write_bytes(cairosvg.svg2png(bytestring=svg.encode(), output_width=WIDTH, output_height=HEIGHT))
    print(f'PASS: wrote {SVG.name}' + (f' and {PNG.name}' if args.png else ''))


if __name__ == '__main__':
    main()
