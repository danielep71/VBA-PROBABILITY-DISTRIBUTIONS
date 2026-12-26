#!/usr/bin/env python3
"""Check that the delivered demo workbook is the one the evidence names (#262).

The excel job of the Distribution Explorer workflow tests
test-results/demo/Probability-Distributions-Demo.xlsm and uploads it with its
reports. This check fails when:

- a report is missing, is not PASS, or names another SHA-256 than the file;
- the file holds an absolute path, an author or a last editor, an external
  link, a data connection or an external relationship;
- a worksheet is saved without sheet protection (contents, objects and
  scenarios), the workbook without structure protection, either with a
  password, or a sheet's unlocked cells are not exactly the input range of
  its plan (#600). Home and README, which have no plan with inputs, have no
  unlocked cell.

It writes delivery-check.json next to the workbook: the digest, size, Excel
environment and the counts of every report. It reads files only.

    python tools/demobuild/check_delivery.py test-results/demo
"""
import argparse
import hashlib
import json
from pathlib import Path
import posixpath
import re
import sys
from xml.etree import ElementTree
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
MAIN = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
RELATION = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
PACKAGE_RELATION = '{http://schemas.openxmlformats.org/package/2006/relationships}'
PASSWORD_ATTRIBUTES = ('password', 'hashValue', 'workbookPassword', 'workbookHashValue', 'revisionsPassword')
CELL = re.compile(r'^([A-Z]+)(\d+)$')


def column_number(letters: str) -> int:
    number = 0
    for letter in letters:
        number = number * 26 + ord(letter) - 64
    return number


def cell_parts(reference: str) -> tuple[str, str]:
    """The column letters and row number of an A1 cell such as D6."""
    match = CELL.match(reference)
    if match is None:
        raise ValueError(f'not an A1 cell reference: {reference!r}')
    return match.group(1), match.group(2)


def cells_of(reference: str) -> set[tuple[int, int]]:
    """The (row, column) cells of an A1 reference such as D6:D16."""
    first, _, last = reference.replace('$', '').partition(':')
    last = last or first
    (c1, r1), (c2, r2) = cell_parts(first), cell_parts(last)
    return {(row, column) for row in range(int(r1), int(r2) + 1)
            for column in range(column_number(c1), column_number(c2) + 1)}


def plan_inputs(directory: Path) -> dict[str, set[tuple[int, int]]]:
    """The input cells of each sheet, from the plans the Evolve scripts applied."""
    inputs: dict[str, set[tuple[int, int]]] = {}
    for path in sorted(directory.glob('*-plan.json')):
        plan = json.loads(path.read_text(encoding='utf-8-sig'))
        layout = plan.get('layout') if isinstance(plan, dict) else None
        if isinstance(layout, dict) and plan.get('sheet') and layout.get('inputs'):
            inputs[str(plan['sheet'])] = cells_of(str(layout['inputs']))
    return inputs


def protection_problems(path: Path, inputs: dict[str, set[tuple[int, int]]]) -> tuple[list[str], dict[str, object]]:
    """Return how the saved protection departs from the policy of #600, and the sheets read."""
    problems: list[str] = []
    sheets: dict[str, list[str]] = {}
    with zipfile.ZipFile(path) as package:
        names = set(package.namelist())
        if 'xl/workbook.xml' not in names:
            return ['xl/workbook.xml is missing'], {}
        book = ElementTree.fromstring(package.read('xl/workbook.xml'))
        lock = book.find(f'{MAIN}workbookProtection')
        if lock is None or lock.get('lockStructure') not in ('1', 'true'):
            problems.append('the workbook structure is not protected')
        elif any(lock.get(name) for name in PASSWORD_ATTRIBUTES):
            problems.append('the workbook protection has a password')
        targets: dict[str, str] = {}
        if 'xl/_rels/workbook.xml.rels' in names:
            for relation in ElementTree.fromstring(package.read('xl/_rels/workbook.xml.rels')):
                target = relation.get('Target', '')
                targets[relation.get('Id', '')] = target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/' + target)
        unlocked_styles: set[int] = set()
        if 'xl/styles.xml' in names:
            xfs = ElementTree.fromstring(package.read('xl/styles.xml')).find(f'{MAIN}cellXfs')
            for index, xf in enumerate(xfs if xfs is not None else []):
                guard = xf.find(f'{MAIN}protection')
                if guard is not None and guard.get('locked') in ('0', 'false'):
                    unlocked_styles.add(index)
        entries = book.find(f'{MAIN}sheets')
        for entry in entries if entries is not None else []:
            name = entry.get('name', '')
            part = targets.get(entry.get(RELATION, ''), '')
            if part not in names:
                problems.append(f'{name}: worksheet part {part or "?"} is missing')
                continue
            sheet = ElementTree.fromstring(package.read(part))
            guard = sheet.find(f'{MAIN}sheetProtection')
            if guard is None:
                problems.append(f'{name}: the sheet is not protected')
            else:
                for attribute in ('sheet', 'objects', 'scenarios'):
                    if guard.get(attribute) not in ('1', 'true'):
                        problems.append(f'{name}: sheetProtection {attribute} is not set')
                if any(guard.get(attribute) for attribute in PASSWORD_ATTRIBUTES):
                    problems.append(f'{name}: the sheet protection has a password')
            unlocked: set[tuple[int, int]] = set()
            for column in sheet.iter(f'{MAIN}col'):
                if int(column.get('style', '0')) in unlocked_styles:
                    problems.append(f'{name}: columns {column.get("min")}-{column.get("max")} are unlocked')
            for row in sheet.iter(f'{MAIN}row'):
                if row.get('customFormat') in ('1', 'true') and int(row.get('s', '0')) in unlocked_styles:
                    problems.append(f'{name}: row {row.get("r")} is unlocked')
            for cell in sheet.iter(f'{MAIN}c'):
                if int(cell.get('s', '0')) in unlocked_styles:
                    letters, number = cell_parts(cell.get('r', ''))
                    unlocked.add((int(number), column_number(letters)))
            expected = inputs.get(name, set())
            if unlocked - expected:
                problems.append(f'{name}: {len(unlocked - expected)} unlocked cell(s) outside the plan inputs')
            if expected - unlocked:
                problems.append(f'{name}: {len(expected - unlocked)} plan input cell(s) are locked')
            sheets[name] = sorted(f'R{r}C{c}' for r, c in unlocked)
    return problems, {'sheets': len(sheets), 'unlocked_cells': {name: len(cells) for name, cells in sheets.items()}}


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
    guarded, protection = protection_problems(workbook, plan_inputs(directory))
    failures.extend(guarded)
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
        'protection': protection,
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
    print('PASS: the delivered workbook is the tested one, holds no path, person or external link, '
          'and is saved protected with only the plan inputs unlocked')


if __name__ == '__main__':
    main()
