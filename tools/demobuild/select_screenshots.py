#!/usr/bin/env python3
"""Choose the documentation screenshots of the demo workbook (#535).

Reads the `demo-screenshots` artifact of a Distribution Explorer run (the PNG
pages and screenshots.json written by render_screenshots.py), takes the first
page of each chosen sheet, re-encodes it losslessly with Pillow (the pixels are
checked identical) and writes it to assets/ with demo-screenshots.json: the
run, commit, workbook hash and Excel build the images come from, and the size
and SHA-256 of each file.

The README sheet is left out: it names the template the workbook layout comes
from, which this repository's documentation does not cite.

    python tools/demobuild/select_screenshots.py --input DIR --run RUN_ID [--output assets]
"""
import argparse
import hashlib
import json
from pathlib import Path
from typing import Any


# Sheet name -> published file name, in workbook order.
CHOSEN = {
    'Home': 'demo-home.png',
    'Explorer': 'demo-explorer.png',
    'Probabilities': 'demo-probabilities.png',
    'Parameters': 'demo-parameters.png',
    'Comparison': 'demo-comparison.png',
    'Tails': 'demo-tails.png',
    'Discrete': 'demo-discrete.png',
    'Risk': 'demo-risk.png',
    'Diagnostics': 'demo-diagnostics.png',
}


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def reencode(source: Path, target: Path) -> tuple[int, int]:
    """Losslessly re-encode one PNG; refuse if any pixel changed."""
    # Pillow is needed only to regenerate the published images; the CI's
    # type check runs without it.
    from PIL import Image  # type: ignore[import-not-found,unused-ignore]
    with Image.open(source) as image:
        image.load()
        image.save(target, format='PNG', optimize=True)
        size = (int(image.size[0]), int(image.size[1]))
        before = image.convert('RGBA').tobytes()
    with Image.open(target) as again:
        if again.convert('RGBA').tobytes() != before:
            raise ValueError(f'pixels changed when re-encoding {source.name}')
    return size


def select(input_dir: Path, output_dir: Path, run: int) -> dict[str, Any]:
    source = json.loads((input_dir / 'screenshots.json').read_text(encoding='utf-8'))
    sheets = {s['sheet']: s for s in source['sheets']}
    missing = [name for name in CHOSEN if name not in sheets]
    if missing:
        raise ValueError(f'sheets missing from the artifact: {missing}')
    output_dir.mkdir(parents=True, exist_ok=True)
    result: dict[str, Any] = {
        'source': 'demo-screenshots artifact of the Distribution Explorer workflow',
        'run': run,
        'commit': source['commit'],
        'workbook_sha256': source['workbook_sha256'],
        'excel_version': source['excel_version'],
        'excel_build': source['excel_build'],
        'dpi': source['dpi'],
        'page': 'first printed page of each sheet',
        'images': [],
    }
    for name, file_name in CHOSEN.items():
        first = sheets[name]['pages'][0]['png']
        target = output_dir / file_name
        width, height = reencode(input_dir / first, target)
        result['images'].append({'sheet': name, 'file': file_name, 'width': width, 'height': height,
                                 'bytes': target.stat().st_size, 'sha256': sha256(target)})
    (output_dir / 'demo-screenshots.json').write_text(json.dumps(result, indent=2) + '\n', encoding='utf-8')
    return result


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument('--input', required=True, type=Path, help='unpacked demo-screenshots artifact')
    parser.add_argument('--run', required=True, type=int, help='the workflow run the artifact comes from')
    parser.add_argument('--output', default=Path('assets'), type=Path)
    args = parser.parse_args()
    result = select(args.input, args.output, args.run)
    total = sum(i['bytes'] for i in result['images'])
    print(f"PASS: {len(result['images'])} images, {total} bytes, from run {args.run}")


if __name__ == '__main__':
    main()
