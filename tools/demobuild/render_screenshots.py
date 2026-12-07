#!/usr/bin/env python3
"""Turn the per-sheet PDFs of the demo workbook into PNG screenshots (#535).

ci/Export-DemoScreenshots.ps1 writes one PDF per sheet and export-manifest.json
on the Excel runner. This script, run on Linux, checks that manifest, renders
every PDF page that carries text to PNG with poppler's pdftoppm and writes
screenshots.json: per sheet, its pages with their file names and pixel sizes,
how many blank pages were left out, and the commit, workbook hash and Excel
build the images come from. A blank page is one where pdftotext finds no text:
formatted but empty cells below a table print as such pages.

    python tools/demobuild/render_screenshots.py --input DIR --output DIR [--dpi 150]
"""
import argparse
import json
from pathlib import Path
import struct
import subprocess
from typing import Any

EXPECTED_SHEETS = 10
PNG_SIGNATURE = b'\x89PNG\r\n\x1a\n'


def load_manifest(directory: str | Path) -> dict[str, Any]:
    """Read and check the runner's export manifest."""
    path = Path(directory) / 'export-manifest.json'
    # PowerShell's Set-Content -Encoding UTF8 writes a byte-order mark.
    data: dict[str, Any] = json.loads(path.read_text(encoding='utf-8-sig'))
    if data.get('status') != 'PASS':
        raise ValueError(f"export did not pass: {data.get('error', 'no reason recorded')}")
    sheets = data.get('sheets') or []
    if len(sheets) != EXPECTED_SHEETS:
        raise ValueError(f'expected {EXPECTED_SHEETS} sheets, manifest lists {len(sheets)}')
    orders = [s['order'] for s in sheets]
    if orders != list(range(1, EXPECTED_SHEETS + 1)):
        raise ValueError(f'sheet order is not 1..{EXPECTED_SHEETS}: {orders}')
    for sheet in sheets:
        name = sheet['pdf']
        if Path(name).name != name or not name.endswith('.pdf'):
            raise ValueError(f'unexpected PDF name: {name!r}')
        if not (Path(directory) / name).is_file():
            raise ValueError(f'missing PDF: {name}')
    return data


def png_size(path: str | Path) -> tuple[int, int]:
    """Width and height from the PNG header, without an imaging library."""
    with open(path, 'rb') as handle:
        head = handle.read(24)
    if head[:8] != PNG_SIGNATURE or head[12:16] != b'IHDR':
        raise ValueError(f'not a PNG file: {path}')
    width, height = struct.unpack('>II', head[16:24])
    return int(width), int(height)


def pages_for(output: str | Path, stem: str) -> list[Path]:
    """The PNG pages pdftoppm wrote for one PDF, in page order."""
    found: list[tuple[int, Path]] = []
    for path in Path(output).glob(f'{stem}-*.png'):
        suffix = path.stem[len(stem) + 1:]
        if suffix.isdigit():
            found.append((int(suffix), path))
    return [path for _, path in sorted(found)]


def page_count(pdf: Path) -> int:
    """Number of pages, from poppler's pdfinfo."""
    info = subprocess.run(['pdfinfo', str(pdf)], check=True, capture_output=True, text=True).stdout
    for line in info.splitlines():
        if line.startswith('Pages:'):
            return int(line.split(':', 1)[1])
    raise ValueError(f'pdfinfo gave no page count for {pdf.name}')


def page_text(pdf: Path, page: int) -> str:
    """Text of one page, from poppler's pdftotext."""
    return subprocess.run(['pdftotext', '-f', str(page), '-l', str(page), str(pdf), '-'],
                          check=True, capture_output=True, text=True).stdout


def kept_pages(texts: list[str]) -> list[int]:
    """1-based numbers of the pages that carry text."""
    return [number for number, text in enumerate(texts, 1) if text.strip()]


def render(input_dir: str | Path, output_dir: str | Path, dpi: int) -> dict[str, Any]:
    manifest = load_manifest(input_dir)
    output = Path(output_dir)
    output.mkdir(parents=True, exist_ok=True)
    result: dict[str, Any] = {key: manifest.get(key) for key in ('commit', 'workbook_sha256', 'excel_version', 'excel_build')}
    result['dpi'] = dpi
    result['sheets'] = []
    for sheet in manifest['sheets']:
        stem = Path(sheet['pdf']).stem
        pdf = Path(input_dir) / sheet['pdf']
        total = page_count(pdf)
        keep = kept_pages([page_text(pdf, n) for n in range(1, total + 1)])
        if not keep:
            raise ValueError(f'no page with text for {sheet["sheet"]}')
        # Kept pages are numbered 1, 2, ... in order, without gaps.
        for index, number in enumerate(keep, 1):
            subprocess.run(['pdftoppm', '-png', '-r', str(dpi), '-f', str(number), '-l', str(number), '-singlefile',
                            str(pdf), str(output / f'{stem}-{index}')], check=True)
        pages = pages_for(output, stem)
        if len(pages) != len(keep):
            raise ValueError(f'expected {len(keep)} pages for {sheet["sheet"]}, found {len(pages)}')
        result['sheets'].append({
            'order': sheet['order'],
            'sheet': sheet['sheet'],
            'pdf_pages': total,
            'blank_pages_left_out': total - len(keep),
            'pages': [{'png': p.name, 'width': png_size(p)[0], 'height': png_size(p)[1]} for p in pages],
        })
    (output / 'screenshots.json').write_text(json.dumps(result, indent=2) + '\n', encoding='utf-8')
    return result


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument('--input', required=True, help='directory with the PDFs and export-manifest.json')
    parser.add_argument('--output', required=True, help='directory for the PNG pages and screenshots.json')
    parser.add_argument('--dpi', type=int, default=150)
    args = parser.parse_args()
    result = render(args.input, args.output, args.dpi)
    pages = sum(len(s['pages']) for s in result['sheets'])
    blank = sum(s['blank_pages_left_out'] for s in result['sheets'])
    print(f"PASS: {len(result['sheets'])} sheets, {pages} pages at {args.dpi} dpi, {blank} blank pages left out")


if __name__ == '__main__':
    main()
