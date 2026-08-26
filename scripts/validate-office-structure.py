#!/usr/bin/env python3
"""Check layout-sensitive XLSX/XLSM/PPTX invariants after template editing."""
from __future__ import annotations

import argparse
import json
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
}


def read_xml(zf: zipfile.ZipFile, name: str):
    return ET.fromstring(zf.read(name))


def xlsx_snapshot(path: Path) -> dict:
    with zipfile.ZipFile(path) as z:
        workbook = read_xml(z, "xl/workbook.xml")
        sheets = [s.attrib.get("name") for s in workbook.findall("x:sheets/x:sheet", NS)]
        sheet_files = sorted(n for n in z.namelist() if n.startswith("xl/worksheets/sheet") and n.endswith(".xml"))
        merges = {}
        dimensions = {}
        for name in sheet_files:
            root = read_xml(z, name)
            key = name.rsplit("/", 1)[-1]
            merges[key] = sorted(x.attrib.get("ref") for x in root.findall("x:mergeCells/x:mergeCell", NS))
            dim = root.find("x:dimension", NS)
            dimensions[key] = dim.attrib.get("ref") if dim is not None else None
        return {
            "kind": "xlsx",
            "sheets": sheets,
            "sheet_count": len(sheets),
            "worksheet_count": len(sheet_files),
            "merges": merges,
            "dimensions": dimensions,
            "has_vba": "xl/vbaProject.bin" in z.namelist(),
        }


def pptx_snapshot(path: Path) -> dict:
    with zipfile.ZipFile(path) as z:
        pres = read_xml(z, "ppt/presentation.xml")
        size = pres.find("p:sldSz", NS)
        slides = sorted(n for n in z.namelist() if n.startswith("ppt/slides/slide") and n.endswith(".xml"))
        shape_counts = {}
        for name in slides:
            root = read_xml(z, name)
            shape_counts[name.rsplit("/", 1)[-1]] = len(root.findall(".//p:cSld/p:spTree/*", NS))
        return {
            "kind": "pptx",
            "slide_count": len(slides),
            "slide_size": dict(size.attrib) if size is not None else {},
            "shape_counts": shape_counts,
            "layout_count": len([n for n in z.namelist() if n.startswith("ppt/slideLayouts/slideLayout") and n.endswith(".xml")]),
            "master_count": len([n for n in z.namelist() if n.startswith("ppt/slideMasters/slideMaster") and n.endswith(".xml")]),
        }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input_file", type=Path)
    parser.add_argument("output_file", type=Path)
    parser.add_argument("--report", type=Path)
    args = parser.parse_args()
    if not args.input_file.is_file() or not args.output_file.is_file():
        print(json.dumps({"status": "error", "message": "input and output files must exist"}))
        return 2
    ext = args.input_file.suffix.lower()
    if ext not in {".xlsx", ".xlsm", ".pptx"} or args.output_file.suffix.lower() != ext:
        print(json.dumps({"status": "error", "message": "input and output must have the same supported extension"}))
        return 2
    try:
        snapshot = pptx_snapshot if ext == ".pptx" else xlsx_snapshot
        before, after = snapshot(args.input_file), snapshot(args.output_file)
        checks = {
            "kind_unchanged": before["kind"] == after["kind"],
            "layout_count_unchanged": (
                before.get("slide_count", before.get("sheet_count"))
                == after.get("slide_count", after.get("sheet_count"))
            ),
        }
        if ext in {".xlsx", ".xlsm"}:
            checks.update({
                "sheet_names_unchanged": before["sheets"] == after["sheets"],
                "merge_ranges_unchanged": before["merges"] == after["merges"],
                "vba_presence_unchanged": before["has_vba"] == after["has_vba"],
            })
        else:
            checks.update({
                "slide_size_unchanged": before["slide_size"] == after["slide_size"],
                "shape_counts_unchanged": before["shape_counts"] == after["shape_counts"],
                "masters_unchanged": before["master_count"] == after["master_count"],
            })
        result = {"status": "success" if all(checks.values()) else "failed", "checks": checks, "before": before, "after": after}
    except (OSError, KeyError, ET.ParseError, zipfile.BadZipFile) as exc:
        result = {"status": "error", "message": str(exc)}
    text = json.dumps(result, ensure_ascii=False, indent=2)
    print(text)
    if args.report:
        args.report.write_text(text + "\n", encoding="utf-8")
    return 0 if result["status"] == "success" else 1


if __name__ == "__main__":
    sys.exit(main())
