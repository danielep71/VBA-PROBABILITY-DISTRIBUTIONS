#!/usr/bin/env python3
"""Turn the per-sheet PDFs of the demo workbook into PNG screenshots (#535).

ci/Export-DemoScreenshots.ps1 writes one PDF per sheet and export-manifest.json
on the Excel runner. This script, run on Linux, checks that manifest, renders
every PDF page to PNG with poppler's pdftoppm and writes screenshots.json:
per sheet, its pages with their file names and pixel sizes, and the commit,
workbook hash and Excel build the images come from.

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


def render(input_dir: str | Path, output_dir: str | Path, dpi: int) -> dict[str, Any]:
    manifest = load_manifest(input_dir)
    output = Path(output_dir)
    output.mkdir(parents=True, exist_ok=True)
    result: dict[str, Any] = {key: manifest.get(key) for key in ('commit', 'workbook_sha256', 'excel_version', 'excel_build')}
    result['dpi'] = dpi
    result['sheets'] = []
    for sheet in manifest['sheets']:
        stem = Path(sheet['pdf']).stem
        subprocess.run(['pdftoppm', '-png', '-r', str(dpi), str(Path(input_dir) / sheet['pdf']), str(output / stem)],
                       check=True)
        pages = pages_for(output, stem)
        if not pages:
            raise ValueError(f'pdftoppm wrote no page for {sheet["sheet"]}')
        result['sheets'].append({
            'order': sheet['order'],
            'sheet': sheet['sheet'],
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
    print(f"PASS: {len(result['sheets'])} sheets, {pages} pages at {args.dpi} dpi")


if __name__ == '__main__':
    main()
