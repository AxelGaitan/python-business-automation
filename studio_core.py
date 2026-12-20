"""Shared workbook operations for local HTTP and browser WebAssembly."""
import base64
import json
import tempfile
import zipfile
from pathlib import Path
from io import BytesIO
from openpyxl import load_workbook
from excel_consolidator import FIELDS, consolidate, demo

LIMIT = 24 * 1024 * 1024

def pack(path):
    return {'name': path.name, 'data': base64.b64encode(path.read_bytes()).decode('ascii')}


def unpack(item, folder):
    name = item['name']
    if not isinstance(name, str) or len(name) > 180 or '/' in name or '\\' in name or not name.lower().endswith('.xlsx'):
        raise ValueError('Choose an .xlsx file with a valid name.')
    raw = base64.b64decode(item['data'], validate=True)
    with zipfile.ZipFile(BytesIO(raw)) as z:
        if len(z.infolist()) > 2000 or sum(i.file_size for i in z.infolist()) > 80 * 1024 * 1024:
            raise ValueError('Workbook exceeds the local safety limit.')
    path = folder / name
    with path.open('xb') as out:
        out.write(raw)
    return path


def inspect(path):
    book = load_workbook(path, read_only=True, data_only=False, keep_links=False)
    try:
        result = []
        for ws in book.worksheets:
            if (ws.max_row or 0) > 100000 or (ws.max_column or 0) > 200:
                raise ValueError('Worksheet exceeds 100,000 rows or 200 columns.')
            headers = [str(c.value) if c.value is not None else '' for c in next(ws.iter_rows(max_row=1), ())]
            result.append({'name': ws.title, 'headers': [h for h in headers if h and headers.count(h) == 1], 'rows': max(0, (ws.max_row or 1)-1)})
        return result
    finally:
        book.close()


def edit_workbook(data, root):
    path = unpack(data['workbook'], root)
    inspect(path)
    edits = data['edits']
    if not isinstance(edits, dict) or len(edits) > 5000:
        raise ValueError('Invalid edit batch.')
    book = load_workbook(path, keep_links=False)
    try:
        ws = book['Master']
        expected = ('Record ID', 'Employee', 'Department', 'Schedule', 'Travel', 'Notes')
        if tuple(ws.cell(1, c).value for c in range(1, 7)) != expected:
            raise ValueError('Invalid master schema.')
        ids = {}
        for row in range(2, ws.max_row+1):
            key = ws.cell(row, 1).value
            if key in ids:
                raise ValueError('Duplicate ID in master.')
            ids[key] = row
        for key, values in edits.items():
            if key not in ids or not isinstance(values, dict):
                raise ValueError('Unknown record ID or invalid edit.')
            for field, value in values.items():
                if field not in expected[3:] or not isinstance(value, str) or len(value) > 2000:
                    raise ValueError('Only manual text fields up to 2000 characters can be edited.')
                cell = ws.cell(ids[key], expected.index(field)+1)
                cell.value = value or None
                if value:
                    cell.data_type = 's'
        target = root/'edited-master.xlsx'
        book.save(target)
        return {'workbook': pack(target)}
    finally:
        book.close()


def handle(action, data):
    with tempfile.TemporaryDirectory() as temp:
        root = Path(temp)
        if action == 'edit':
            return edit_workbook(data, root)
        if action == 'demo':
            sample = root/'sample'
            demo(sample)
            return {'files': [pack(p) for p in sorted((sample/'sources').glob('*.xlsx'))]}
        folder = root/'sources'; folder.mkdir()
        items = data['files']
        if not isinstance(items, list) or not 1 <= len(items) <= 30:
            raise ValueError('Select between 1 and 30 workbooks.')
        paths = [unpack(i, folder) for i in items]
        metadata = [{'name': p.name, 'sheets': inspect(p)} for p in paths]
        if action == 'inspect':
            return {'files': metadata}
        if action != 'merge':
            raise ValueError('Unknown operation.')
        manifest = data['manifest']
        if not isinstance(manifest, list) or {m['file'] for m in manifest} != {p.name for p in paths} or len(manifest) != len(paths):
            raise ValueError('Map at least one sheet in each source workbook.')
        for m in manifest:
            if not m['sheets']:
                raise ValueError('Select at least one sheet in each workbook.')
            for mapping in m['sheets'].values():
                if set(mapping) != set(FIELDS) or any(not v for v in mapping.values()):
                    raise ValueError('Complete each selected sheet mapping.')
        previous = None
        if data.get('previous'):
            prior = root/'prior'; prior.mkdir()
            previous = unpack(data['previous'], prior)
            inspect(previous)
        config = root/'manifest.json'; config.write_text(json.dumps(manifest), encoding='utf-8')
        output = root/'consolidated.xlsx'
        stats = consolidate(folder, config, output, previous)
        book = load_workbook(output, read_only=True, data_only=True)
        try:
            rows = list(book['Master'].iter_rows(min_row=2, max_row=min(book['Master'].max_row, 51), values_only=True))
        finally:
            book.close()
        return {'stats': stats, 'rows': rows, 'workbook': pack(output)}

