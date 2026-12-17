"""Inspect cached XLSX results, optionally recalculating a disposable copy with Calc."""

import argparse
import json
from pathlib import Path
import subprocess
import tempfile

from openpyxl import load_workbook


def inspect(source, calculated):
    original = load_workbook(source, read_only=True, keep_links=False)
    results = load_workbook(calculated, read_only=True, data_only=True, keep_links=False)
    formulas = load_workbook(calculated, read_only=True, keep_links=False)
    report = {'mode': 'cached' if source == calculated else 'temporary_calc_copy',
              'formulas': 0, 'issues': []}
    try:
        for sheet in original:
            name = sheet.title
            if name not in formulas.sheetnames:
                report['issues'].append({'sheet': name, 'issue': 'missing_sheet'})
                continue
            # Stream rows in parallel. Calc can drop trailing blank rows or cells.
            source_rows = sheet.iter_rows()
            formula_rows = formulas[name].iter_rows()
            result_rows = results[name].iter_rows()
            for row in source_rows:
                saved = next(formula_rows, ())
                values = next(result_rows, ())
                for i, cell in enumerate(row):
                    if cell.data_type != 'f':
                        continue
                    report['formulas'] += 1
                    location = {'sheet': name, 'cell': cell.coordinate}
                    if i >= len(saved) or saved[i].data_type != 'f':
                        report['issues'].append(dict(location, issue='formula_lost'))
                    elif i >= len(values) or values[i].value is None:
                        report['issues'].append(dict(location, issue='blank_or_uncached'))
                    elif values[i].data_type == 'e':
                        report['issues'].append(dict(location, issue='error', error=values[i].value))
    finally:
        for book in (original, results, formulas):
            book.close()
    return report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('workbook', type=Path)
    parser.add_argument('--recalculate', action='store_true',
                        help='Open a trusted XLSX in LibreOffice. The converted file is discarded.')
    args = parser.parse_args()
    source = args.workbook.resolve()
    if not source.is_file() or source.suffix.lower() != '.xlsx':
        parser.error('Supply an existing .xlsx file.')
    if not args.recalculate:
        report = inspect(source, source)
    else:
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp).resolve()
            profile = (folder / 'profile').as_uri()
            try:
                subprocess.run(['soffice', '-env:UserInstallation=' + profile, '--headless',
                                '--convert-to', 'xlsx', '--outdir', str(folder), str(source)],
                               check=True, timeout=120, capture_output=True)
            except (OSError, subprocess.SubprocessError) as exc:
                parser.error(f'LibreOffice conversion failed: {exc}')
            output = folder / (source.stem + '.xlsx')
            if not output.is_file():
                parser.error('Calc produced no workbook. Check the file and Calc installation.')
            report = inspect(source, output)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 1 if report['issues'] else 0


if __name__ == '__main__':
    raise SystemExit(main())
