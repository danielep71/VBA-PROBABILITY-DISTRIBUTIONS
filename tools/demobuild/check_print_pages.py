#!/usr/bin/env python3
"""Fail if a printed page of the demo workbook is blank (#253).

ci/Test-DemoBarAndPrint.ps1 exports every sheet as Excel prints it, with the
workbook's own print area and page setup, into test-results/demo/print. A
page without any text is a page of formatted empty cells: the print area is
too large. Needs pdftotext and pdfinfo (poppler-utils).

    python tools/demobuild/check_print_pages.py test-results/demo/print
"""
import argparse
import json
from pathlib import Path
import subprocess
import sys


def pages(pdf: Path) -> int:
    info = subprocess.run(['pdfinfo', str(pdf)], check=True, capture_output=True, text=True).stdout
    return int(next(line.split()[1] for line in info.splitlines() if line.startswith('Pages:')))


def text(pdf: Path, page: int) -> str:
    return subprocess.run(['pdftotext', '-f', str(page), '-l', str(page), str(pdf), '-'],
                          check=True, capture_output=True, text=True).stdout


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument('directory', type=Path)
    args = parser.parse_args()
    pdfs = sorted(args.directory.glob('*.pdf'))
    if len(pdfs) != 10:
        sys.exit(f'Expected ten printed sheets, found {len(pdfs)}')
    report: dict[str, dict[str, object]] = {}
    failures: list[str] = []
    for pdf in pdfs:
        count = pages(pdf)
        blank = [page for page in range(1, count + 1) if not text(pdf, page).strip()]
        report[pdf.name] = {'pages': count, 'blank_pages': blank}
        if blank:
            failures.append(f'{pdf.name}: blank pages {blank}')
    (args.directory / 'print-pages.json').write_text(json.dumps(report, indent=2) + '\n', encoding='utf-8')
    print(json.dumps(report, indent=2))
    if failures:
        sys.exit('Blank printed pages: ' + '; '.join(failures))
    print('PASS: no blank printed page')


if __name__ == '__main__':
    main()
