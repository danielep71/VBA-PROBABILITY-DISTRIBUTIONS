#!/usr/bin/env python3
"""Check that the delivered demo workbook is the one the evidence names (#262).

The excel job of the Distribution Explorer workflow tests
test-results/demo/Probability-Distributions-Demo.xlsm and uploads it with its
reports. This check fails when:

- a report is missing, is not PASS, or names another SHA-256 than the file;
- the file holds an absolute path, an author or a last editor, an external
  link, a data connection or an external relationship.

It writes delivery-check.json next to the workbook: the digest, size, Excel
environment and the counts of every report. It reads files only.

    python tools/demobuild/check_delivery.py test-results/demo
"""
import argparse
import hashlib
import json
from pathlib import Path
import re
import sys
import zipfile

WORKBOOK = 'Probability-Distributions-Demo.xlsm'
REPORTS = (
    'udf-registration-report.json',
    'explorer-states-report.json',
    'explorer-report.json',
    'probabilities-report.json',
    'parameters-report.json',
    'comparison-report.json',
    'tails-report.json',
    'discrete-report.json',
    'risk-report.json',
    'diagnostics-report.json',
    'explorer-ui-report.json',
    'bar-and-print-report.json',
    'handler-errors-report.json',
    'excel-open-report.json',
)
COUNTS = ('cases', 'quantiles', 'roundtrips', 'curves', 'points', 'scenarios', 'trials',
          'table_rows', 'registered', 'largest_relative_error')
PATH = re.compile(rb'[A-Za-z]:\\\\?[A-Za-z0-9_ .-]+\\|\\\\Users\\\\|/home/|/Users/')
PERSON = re.compile(r'<(dc:creator|cp:lastModifiedBy)>([^<]*)</')


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest().upper()


def package_problems(path: Path) -> tuple[list[str], dict[str, object]]:
    """Return what must not be in a delivered workbook, and what is worth recording."""
    problems: list[str] = []
    with zipfile.ZipFile(path) as package:
        names = package.namelist()
        for name in names:
            lower = name.lower()
            if lower.startswith('xl/externallinks/') or lower == 'xl/connections.xml' or lower.startswith('xl/querytables/'):
                problems.append(f'external content part: {name}')
            data = package.read(name)
            if name.endswith('.rels') and b'TargetMode="External"' in data:
                problems.append(f'external relationship in {name}')
            if b'absPath' in data:
                problems.append(f'absolute path element in {name}')
            # The VBA project keeps the standard type-library paths of Office and Windows.
            if name != 'xl/vbaProject.bin' and PATH.search(data):
                problems.append(f'machine path in {name}')
            if name == 'xl/vbaProject.bin' and re.search(rb'\\Users\\|/home/', data):
                problems.append(f'user path in {name}')
        core = package.read('docProps/core.xml').decode('utf-8') if 'docProps/core.xml' in names else ''
        for field, value in PERSON.findall(core):
            if value.strip():
                problems.append(f'docProps/core.xml {field} is set')
        facts = {
            'parts': len(names),
            'python_in_excel_part': 'xl/python.xml' in names,
            'custom_ui': [name for name in names if name.startswith('customUI/')],
        }
    return problems, facts


def check(directory: Path) -> tuple[dict[str, object], list[str]]:
    workbook = directory / WORKBOOK
    failures: list[str] = []
    if not workbook.is_file():
        return {}, [f'{WORKBOOK} is missing']
    digest = sha256(workbook)
    environments: set[tuple[object, object]] = set()
    reports: dict[str, dict[str, object]] = {}
    for name in REPORTS:
        path = directory / name
        if not path.is_file():
            failures.append(f'{name} is missing')
            continue
        report = json.loads(path.read_text(encoding='utf-8-sig'))
        status = report.get('status')
        if status != 'PASS':
            failures.append(f'{name} is {status}')
        named = str(report.get('sha256', '')).upper()
        if named != digest:
            failures.append(f'{name} names {named or "no digest"}, the file is {digest}')
        if 'excel_build' in report:
            environments.add((report.get('excel_version'), report.get('excel_build')))
        reports[name] = {'status': status, **{key: report[key] for key in COUNTS if key in report}}
    if len(environments) > 1:
        failures.append(f'the reports come from different Excel builds: {sorted(map(str, environments))}')
    opened = directory / 'excel-open-report.json'
    architecture = ''
    if opened.is_file():
        report = json.loads(opened.read_text(encoding='utf-8-sig'))
        architecture = str(report.get('excel_architecture', ''))
        if report.get('original_unchanged') != 'PASS':
            failures.append('excel-open-report.json does not show the delivered file unchanged by the save test')
    problems, facts = package_problems(workbook)
    failures.extend(problems)
    manifest = directory / 'manifest.json'
    commit = json.loads(manifest.read_text(encoding='utf-8')).get('commit') if manifest.is_file() else None
    record = {
        'workbook': WORKBOOK,
        'sha256': digest,
        'size_bytes': workbook.stat().st_size,
        'source_commit': commit,
        'excel': [{'version': version, 'build': build} for version, build in sorted(map(lambda e: (str(e[0]), str(e[1])), environments))],
        'excel_architecture': architecture,
        'package': facts,
        'reports': reports,
        'status': 'FAIL' if failures else 'PASS',
        'failures': failures,
    }
    return record, failures


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument('directory', type=Path)
    args = parser.parse_args()
    record, failures = check(args.directory)
    text = json.dumps(record, indent=2) + '\n'
    if record:
        (args.directory / 'delivery-check.json').write_text(text, encoding='utf-8')
    print(text)
    if failures:
        sys.exit('Delivered workbook check failed: ' + '; '.join(failures))
    print('PASS: the delivered workbook is the tested one and holds no path, person or external link')


if __name__ == '__main__':
    main()
