"""Merge trusted Excel snapshots while retaining user edits by stable ID."""
import argparse
import json
import re
import tempfile
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

FIELDS = ("Record ID", "Employee", "Department")
MANUAL = ("Schedule", "Travel", "Notes")
TRACE = ("Source file", "Source sheet", "Source row")
HEADERS = FIELDS + MANUAL + TRACE


def read_rows(path, sheet, fields):
    book = load_workbook(path, read_only=True, data_only=False, keep_links=False)
    try:
        if sheet not in book.sheetnames:
            raise ValueError(f"{path.name}: missing sheet {sheet}")
        rows = book[sheet].iter_rows()
        headers = [c.value for c in next(rows, ())]
        if any(headers.count(f) != 1 for f in fields):
            raise ValueError(f"{path.name}/{sheet}: missing or duplicate required header")
        idx = [headers.index(f) for f in fields]
        for number, row in enumerate(rows, 2):
            cells = [row[i] for i in idx]
            values = tuple(c.value for c in cells)
            if all(v is None for v in values):
                continue
            if any(c.data_type in ("f", "e") for c in cells):
                raise ValueError(f"{path.name}/{sheet}/{number}: formula or Excel error")
            yield number, values
    finally:
        book.close()


def stable_id(value):
    if not isinstance(value, str) or not re.fullmatch(r"[A-Za-z0-9_-]{1,64}", value):
        raise ValueError(f"Invalid text record ID: {value!r}")
    return value


def source_records(folder, manifest):
    result = {}
    for entry in manifest:
        path = folder / entry["file"]
        if path.resolve().parent != folder or path.suffix.lower() != ".xlsx":
            raise ValueError("Source must be an .xlsx file directly inside input folder")
        for sheet, mapping in entry["sheets"].items():
            selected = tuple(mapping[f] for f in FIELDS)
            if len(set(selected)) != len(FIELDS):
                raise ValueError("Source mapping must use distinct headers")
            for number, values in read_rows(path, sheet, selected):
                key = stable_id(values[0])
                if key in result:
                    raise ValueError(f"Duplicate source ID: {key}")
                if any(not isinstance(v, str) or not v.strip() for v in values[1:]):
                    raise ValueError(f"{key}: Employee and Department must be nonempty text")
                result[key] = (*values, path.name, sheet, number)
    return result


def previous_records(path):
    result = {}
    if path is None:
        return result
    for sheet in ("Master", "Archived"):
        for _, values in read_rows(path, sheet, HEADERS):
            key = stable_id(values[0])
            if key in result:
                raise ValueError(f"Duplicate previous ID: {key}")
            result[key] = values
    return result


def add_sheet(book, name, headers, rows):
    ws = book.create_sheet(name)
    ws.append(headers)
    for values in rows:
        ws.append(values)
        for cell in ws[ws.max_row]:
            if isinstance(cell.value, str):
                cell.data_type = "s"
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="18334B")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    ws.sheet_view.showGridLines = False
    for i, header in enumerate(headers, 1):
        ws.column_dimensions[get_column_letter(i)].width = max(18, min(42, len(header)+8))
        if header in MANUAL:
            for col in ws.iter_cols(min_col=i, max_col=i, min_row=2):
                for cell in col:
                    cell.fill = PatternFill("solid", fgColor="E1F3E9")


def consolidate(folder, config, output, previous=None):
    folder, output = Path(folder).resolve(), Path(output).resolve()
    previous = Path(previous).resolve() if previous is not None else None
    if output.suffix.lower() != ".xlsx" or folder in output.parents or output == previous:
        raise ValueError("Choose a new .xlsx output outside the input folder")
    if output.exists():
        raise FileExistsError(output)
    manifest = json.loads(Path(config).read_text(encoding="utf-8"))
    if not isinstance(manifest, list) or not manifest:
        raise ValueError("Manifest must contain at least one source")
    current = source_records(folder, manifest)
    if not current:
        raise ValueError("No source records; refusing empty refresh")
    old = previous_records(previous)
    active = []
    for key, record in sorted(current.items()):
        edits = old[key][3:6] if key in old else (None, None, None)
        active.append((*record[:3], *edits, *record[3:]))
    archived = [old[k] for k in sorted(old.keys() - current.keys())]
    stats = {"Active": len(active), "New": len(current.keys()-old.keys()),
             "Retained IDs": len(current.keys() & old.keys()), "Archived": len(archived)}
    book = Workbook()
    book.remove(book.active)
    add_sheet(book, "Master", HEADERS, active)
    add_sheet(book, "Archived", HEADERS, archived)
    add_sheet(book, "Summary", ("Metric", "Count"), list(stats.items()))
    output.parent.mkdir(parents=True, exist_ok=True)
    try:
        with tempfile.TemporaryDirectory(dir=output.parent) as tmp:
            staged = Path(tmp) / "result.xlsx"
            book.save(staged)
            # Exclusive creation prevents accidentally overwriting another run.
            import os
            import sys
            if sys.platform == "emscripten":
                # Browser MEMFS does not support hard links; preserve exclusive creation.
                with output.open("xb") as dest:
                    dest.write(staged.read_bytes())
            else:
                os.link(staged, output)
    finally:
        book.close()
    return stats


def demo(root):
    root = Path(root)
    root.mkdir()
    sources = root / "sources"
    sources.mkdir()
    manifest = []
    for i in range(1, 8):
        name = f"branch-{i}.xlsx"
        book = Workbook()
        book.remove(book.active)
        mapping = {}
        for j in range(1, 3):
            sheet = f"Team {j}"
            ws = book.create_sheet(sheet)
            ws.append(("Staff", "Code", "Unit"))
            for k in range(1, 4):
                ws.append((f"Demo employee {i}-{j}-{k}", f"E-{i}{j}{k}", f"Branch {i}"))
            mapping[sheet] = dict(zip(FIELDS, ("Code", "Staff", "Unit")))
        book.save(sources / name)
        book.close()
        manifest.append({"file": name, "sheets": mapping})
    (root/"manifest.json").write_text(json.dumps(manifest, indent=2), encoding="utf-8")
    return consolidate(sources, root/"manifest.json", root/"master-v1.xlsx")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    sample = sub.add_parser("demo")
    sample.add_argument("directory", type=Path)
    merge = sub.add_parser("merge")
    for arg in ("folder", "config", "output"):
        merge.add_argument(arg, type=Path)
    merge.add_argument("--previous", type=Path)
    args = parser.parse_args()
    try:
        stats = demo(args.directory) if args.command == "demo" else consolidate(
            args.folder, args.config, args.output, args.previous)
    except (ValueError, OSError, KeyError, TypeError) as error:
        parser.exit(2, f"Error: {error}\n")
    print(json.dumps(stats, indent=2))


if __name__ == "__main__":
    main()
