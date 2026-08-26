#!/usr/bin/env python3
import argparse
import json
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"


def w_attr(element, name):
    if element is None:
        return None
    return element.attrib.get(f"{W}{name}")


def child(element, tag):
    return element.find(f"{W}{tag}") if element is not None else None


def children(element, tag):
    return element.findall(f"{W}{tag}") if element is not None else []


def compact_attrs(element):
    if element is None:
        return None
    return {k.split("}", 1)[-1]: v for k, v in sorted(element.attrib.items())}


def border_fingerprint(parent):
    borders = child(parent, "tblBorders")
    if borders is None:
        borders = child(parent, "tcBorders")
    if borders is None:
        return None
    result = {}
    for side in ("top", "left", "bottom", "right", "insideH", "insideV", "tl2br", "tr2bl"):
        node = child(borders, side)
        if node is not None:
            result[side] = compact_attrs(node)
    return result


def table_fingerprint(tbl):
    tbl_pr = child(tbl, "tblPr")
    tbl_grid = child(tbl, "tblGrid")
    rows = []
    for tr in children(tbl, "tr"):
        row_cells = []
        for tc in children(tr, "tc"):
            tc_pr = child(tc, "tcPr")
            row_cells.append(
                {
                    "gridSpan": w_attr(child(tc_pr, "gridSpan"), "val"),
                    "vMerge": w_attr(child(tc_pr, "vMerge"), "val"),
                    "tcW": compact_attrs(child(tc_pr, "tcW")),
                    "vAlign": w_attr(child(tc_pr, "vAlign"), "val"),
                    "borders": border_fingerprint(tc_pr),
                }
            )
        rows.append(row_cells)
    return {
        "tblW": compact_attrs(child(tbl_pr, "tblW")),
        "tblInd": compact_attrs(child(tbl_pr, "tblInd")),
        "tblLayout": compact_attrs(child(tbl_pr, "tblLayout")),
        "tblBorders": border_fingerprint(tbl_pr),
        "grid": [w_attr(col, "w") for col in children(tbl_grid, "gridCol")],
        "rows": rows,
    }


def document_parts(docx_path):
    with zipfile.ZipFile(docx_path) as zf:
        names = set(zf.namelist())
        targets = ["word/document.xml"]
        targets.extend(sorted(n for n in names if n.startswith("word/header") and n.endswith(".xml")))
        targets.extend(sorted(n for n in names if n.startswith("word/footer") and n.endswith(".xml")))
        for name in targets:
            if name in names:
                yield name, zf.read(name)


def snapshot(docx_path):
    result = []
    for part_name, payload in document_parts(docx_path):
        root = ET.fromstring(payload)
        tables = []
        for idx, tbl in enumerate(root.iter(f"{W}tbl"), start=1):
            tables.append(table_fingerprint(tbl))
        result.append({"part": part_name, "tableCount": len(tables), "tables": tables})
    return result


def compare(before, after):
    messages = []
    if len(before) != len(after):
        messages.append(f"Part count changed: {len(before)} -> {len(after)}")
        return messages

    for part_idx, (left_part, right_part) in enumerate(zip(before, after), start=1):
        if left_part["part"] != right_part["part"]:
            messages.append(f"Part {part_idx} changed: {left_part['part']} -> {right_part['part']}")
            continue
        part = left_part["part"]
        if left_part["tableCount"] != right_part["tableCount"]:
            messages.append(
                f"{part}: table count changed {left_part['tableCount']} -> {right_part['tableCount']}"
            )
            continue
        for table_idx, (left_tbl, right_tbl) in enumerate(zip(left_part["tables"], right_part["tables"]), start=1):
            if left_tbl["grid"] != right_tbl["grid"]:
                messages.append(f"{part} table {table_idx}: grid columns changed")
            if left_tbl["tblW"] != right_tbl["tblW"]:
                messages.append(f"{part} table {table_idx}: table width changed")
            if left_tbl["tblInd"] != right_tbl["tblInd"]:
                messages.append(f"{part} table {table_idx}: table indent changed")
            if left_tbl["tblLayout"] != right_tbl["tblLayout"]:
                messages.append(f"{part} table {table_idx}: table layout changed")
            if left_tbl["tblBorders"] != right_tbl["tblBorders"]:
                messages.append(f"{part} table {table_idx}: table borders changed")
            if len(left_tbl["rows"]) != len(right_tbl["rows"]):
                messages.append(
                    f"{part} table {table_idx}: row count changed {len(left_tbl['rows'])} -> {len(right_tbl['rows'])}"
                )
                continue
            for row_idx, (left_row, right_row) in enumerate(zip(left_tbl["rows"], right_tbl["rows"]), start=1):
                if len(left_row) != len(right_row):
                    messages.append(
                        f"{part} table {table_idx} row {row_idx}: cell count changed {len(left_row)} -> {len(right_row)}"
                    )
                    continue
                for cell_idx, (left_cell, right_cell) in enumerate(zip(left_row, right_row), start=1):
                    if left_cell != right_cell:
                        messages.append(
                            f"{part} table {table_idx} row {row_idx} cell {cell_idx}: cell framework changed"
                        )
    return messages


def main():
    parser = argparse.ArgumentParser(
        description="Compare DOCX table framework before and after content edits."
    )
    parser.add_argument("before", help="Original .docx")
    parser.add_argument("after", help="Edited .docx")
    parser.add_argument("--report", help="Write JSON report to this path")
    args = parser.parse_args()

    before_path = Path(args.before)
    after_path = Path(args.after)
    before_snapshot = snapshot(before_path)
    after_snapshot = snapshot(after_path)
    differences = compare(before_snapshot, after_snapshot)
    report = {
        "before": str(before_path.resolve()),
        "after": str(after_path.resolve()),
        "ok": len(differences) == 0,
        "differences": differences,
        "beforeSnapshot": before_snapshot,
        "afterSnapshot": after_snapshot,
    }

    if args.report:
        report_path = Path(args.report)
        report_path.parent.mkdir(parents=True, exist_ok=True)
        report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    print(json.dumps({"ok": report["ok"], "differences": differences}, ensure_ascii=False, indent=2))
    return 0 if report["ok"] else 2


if __name__ == "__main__":
    sys.exit(main())


