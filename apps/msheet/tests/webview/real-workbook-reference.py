"""Read-only independent oracle and download inspection for the public rehearsal.

Run with bundled Python. Never writes XLSX files or adjusts source workbooks.
"""
import hashlib
import json
import sys
from urllib.request import urlopen
from datetime import datetime, date
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils.datetime import to_excel

ROOT = Path(__file__).resolve().parents[4]
OUT = ROOT / '.tmp/real-workbook-pilot'
NAMES = ['foxton-budget', 'stanton-monitoring', 'reigate-assets']
SOURCES = {
    'foxton-budget': ('https://www.foxton-pc.gov.uk/uploads/foxton-budget-2024-to-2025-8.xlsx?v=1753901823', '3e5e5fd4cdbf81cf05c2c642538fb9fdcd691377e5d54602a855cf3618cff0e5'),
    'stanton-monitoring': ('https://web-cdn.org/s/1242/file/Finance/Budget-Monitoring/25-26/Budget-Monitoring-End-of-Q1.xlsx?r=24830', 'e9fda8ea7eee1afbb11295492a4c332cafe75fea12c0091416750d6dde2bcad9'),
    'reigate-assets': ('https://www.reigate-banstead.gov.uk/download/downloads/id/7119/asset_register_dataset.xlsx', 'b86560a2d97a2999bb1b6be83e50848bc7440b41de21bcf0e280d23bc220dde1'),
}

if '--download' in sys.argv:
    (OUT/'originals').mkdir(parents=True, exist_ok=True)
    for name, (url, digest) in SOURCES.items():
        path = OUT/'originals'/(name+'.xlsx')
        content = path.read_bytes() if path.exists() else urlopen(url, timeout=30).read()
        assert hashlib.sha256(content).hexdigest() == digest, f'{name}: public source changed; review before using'
        if not path.exists():
            path.write_bytes(content)


def read(path):
    book = load_workbook(path, data_only=False)
    cached = load_workbook(path, data_only=True)
    sheets = []
    for sheet in book:
        cells = []
        for row in sheet:
            for cell in row:
                if cell.value is None:
                    continue
                value = cached[sheet.title][cell.coordinate].value
                if isinstance(value, (datetime, date)):
                    value = to_excel(value, book.epoch)
                cells.append(dict(ref=cell.coordinate, row=cell.row-1, col=cell.column-1,
                                  type=cell.data_type, value=value,
                                  formula=(cell.value if isinstance(cell.value, str) else cell.value.text) if cell.data_type == 'f' else None,
                                  format=cell.number_format))
        sheets.append(dict(name=sheet.title, rows=sheet.max_row, cols=sheet.max_column,
                           populated=len(cells), formulas=sum(c['formula'] is not None for c in cells), cells=cells))
    return dict(sha256=hashlib.sha256(path.read_bytes()).hexdigest(), sheets=sheets)


if '--exports' not in sys.argv:
    data = {name: read(OUT / 'originals' / (name+'.xlsx')) for name in NAMES}
    for name, book in data.items():
        assert book['sha256'] == SOURCES[name][1], f'{name}: expected untouched public original'
        assert sum(s['populated'] for s in book['sheets']) <= 20000
        assert sum(s['formulas'] for s in book['sheets']) <= 5000
    (OUT/'reference.json').write_text(json.dumps(data, indent=2))
    for name, book in data.items():
        print(name, [(s['name'], s['populated'], s['formulas']) for s in book['sheets']])
else:
    # Expected edited results are literals derived from the published input,
    # independent arithmetic, and the explicit hypothetical task changes.
    controls = {
        'foxton-budget': ('Budget Calc', {'E11': 2350, 'E52': 5000, 'E33': 20775,
                                        'E55': 11785.75}),
        'stanton-monitoring': ('Sheet1', {'E6': 225.68, 'F7': 1600,
                                        'O6': 225.68, 'Q6': -296.49,
                                        'P7': 15200, 'Q7': -4111.07,
                                        'O18': 31442.33, 'P18': 44824.85}),
        'reigate-assets': ('Asset Register Dataset November', {'A2': 68170412,
                                        'B2': 'A00001', 'M2': 'N', 'W2': 74}),
    }
    for name, (sheet, expected) in controls.items():
        path = OUT/(name+'-downloads')/(name+'.xlsx')
        book = read(path)
        cells = {c['ref']: c for s in book['sheets'] if s['name'] == sheet for c in s['cells']}
        for ref, value in expected.items():
            actual = cells[ref]['value']
            assert abs(actual-value) < 1e-7 if isinstance(value, (int, float)) else actual == value, (name, ref, actual, value)
        assert cells['B2']['type'] == 's' if name == 'reigate-assets' else True
        original = read(OUT/'originals'/(name+'.xlsx'))
        overrides = {'foxton-budget': {'E11', 'E52'},
                     'stanton-monitoring': {'E6', 'F7'},
                     'reigate-assets': {'M2'}}[name]
        inspected = 0
        for source_sheet, export_sheet in zip(original['sheets'], book['sheets'], strict=True):
            assert source_sheet['name'] == export_sheet['name']
            exported = {c['ref']: c for c in export_sheet['cells']}
            for source in source_sheet['cells']:
                saved = exported[source['ref']]
                assert saved['formula'] == source['formula'], (name, source['ref'], 'formula changed')
                if source['formula'] is None and not (source_sheet['name'] == sheet and source['ref'] in overrides):
                    assert saved['value'] == source['value'], (name, source['ref'], 'literal changed')
                    assert saved['type'] == source['type'] or {saved['type'], source['type']} <= {'n', 'd'}, (name, source['ref'], 'stored type changed')
                inspected += 1
        (OUT/(name+'-export-reference.json')).write_text(json.dumps(book, indent=2))
        print(name, inspected, 'original cells: independent XLSX stored types/formulas, preserved literals and task caches inspected')
