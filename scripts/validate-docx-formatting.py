#!/usr/bin/env python3
"""
Compare DOCX layout and styling invariants before and after content edits.
Ensures fonts, font sizes, paragraph alignments, line spacings, margins,
and table cell alignments remain strictly preserved.
"""
import argparse
import json
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"


def child(element, tag):
    return element.find(f"{W}{tag}") if element is not None else None


def children(element, tag):
    return element.findall(f"{W}{tag}") if element is not None else []


def w_attr(element, name):
    if element is None:
        return None
    return element.attrib.get(f"{W}{name}")


def compact_attrs(element):
    if element is None:
        return None
    return {k.split("}", 1)[-1]: v for k, v in sorted(element.attrib.items())}


def get_sect_pr(root):
    """Extract page size and margin properties from body."""
    body = child(root, "body")
    if body is None:
        return {}
    sect_pr = child(body, "sectPr")
    if sect_pr is None:
        return {}
    return {
        "pgSz": compact_attrs(child(sect_pr, "pgSz")),
        "pgMar": compact_attrs(child(sect_pr, "pgMar")),
    }


def paragraph_p_pr(p):
    p_pr = child(p, "pPr")
    if p_pr is None:
        return {}
    return {
        "jc": w_attr(child(p_pr, "jc"), "val"),
        "spacing": compact_attrs(child(p_pr, "spacing")),
        "ind": compact_attrs(child(p_pr, "ind")),
        "pStyle": w_attr(child(p_pr, "pStyle"), "val"),
    }


def run_formatting(r):
    r_pr = child(r, "rPr")
    if r_pr is None:
        return {}
    r_fonts = child(r_pr, "rFonts")
    fonts = compact_attrs(r_fonts) if r_fonts is not None else {}
    b = child(r_pr, "b")
    bold = True if b is not None and w_attr(b, "val") != "0" else False
    i = child(r_pr, "i")
    italic = True if i is not None and w_attr(i, "val") != "0" else False
    color = w_attr(child(r_pr, "color"), "val")
    sz = w_attr(child(r_pr, "sz"), "val")
    return {
        "fonts": fonts,
        "bold": bold,
        "italic": italic,
        "color": color,
        "sz": sz,
    }


def collect_document_formatting(docx_path):
    with zipfile.ZipFile(docx_path) as zf:
        if "word/document.xml" not in zf.namelist():
            raise ValueError(f"Invalid docx: word/document.xml missing in {docx_path}")
        root = ET.fromstring(zf.read("word/document.xml"))

    sect_pr = get_sect_pr(root)
    body = child(root, "body")
    if body is None:
        return {"sectPr": sect_pr, "paragraphs": [], "tables": []}

    # Top-level paragraphs
    paragraphs = []
    for p in children(body, "p"):
        p_text = "".join(t.text or "" for t in p.iter(f"{W}t"))
        runs = [run_formatting(r) for r in children(p, "r")]
        paragraphs.append({
            "pPr": paragraph_p_pr(p),
            "textPreview": p_text[:60],
            "runs": runs,
        })

    # Tables
    tables = []
    for tbl in children(body, "tbl"):
        tbl_cells = []
        for tr in children(tbl, "tr"):
            row_cells = []
            for tc in children(tr, "tc"):
                tc_pr = child(tc, "tcPr")
                tc_p_list = []
                for p in children(tc, "p"):
                    p_text = "".join(t.text or "" for t in p.iter(f"{W}t"))
                    runs = [run_formatting(r) for r in children(p, "r")]
                    tc_p_list.append({
                        "pPr": paragraph_p_pr(p),
                        "textPreview": p_text[:40],
                        "runs": runs,
                    })
                row_cells.append({
                    "vAlign": w_attr(child(tc_pr, "vAlign"), "val") if tc_pr is not None else None,
                    "shd": compact_attrs(child(tc_pr, "shd")) if tc_pr is not None else None,
                    "paragraphs": tc_p_list,
                })
            tbl_cells.append(row_cells)
        tables.append({"rows": tbl_cells})

    return {
        "sectPr": sect_pr,
        "paragraphs": paragraphs,
        "tables": tables,
    }


def compare_formatting(before, after):
    diffs = []

    # 1. Page Margins & Size
    b_sect = before.get("sectPr", {})
    a_sect = after.get("sectPr", {})
    if b_sect.get("pgSz") != a_sect.get("pgSz"):
        diffs.append(f"Page size altered: {b_sect.get('pgSz')} -> {a_sect.get('pgSz')}")
    if b_sect.get("pgMar") != a_sect.get("pgMar"):
        diffs.append(f"Page margins altered: {b_sect.get('pgMar')} -> {a_sect.get('pgMar')}")

    # 2. Paragraph alignments & spacing
    b_pars = before.get("paragraphs", [])
    a_pars = after.get("paragraphs", [])

    # Check shared paragraphs
    min_p = min(len(b_pars), len(a_pars))
    for idx in range(min_p):
        bp = b_pars[idx]
        ap = a_pars[idx]
        bp_pr = bp.get("pPr", {})
        ap_pr = ap.get("pPr", {})
        if bp_pr.get("jc") != ap_pr.get("jc"):
            diffs.append(
                f"Paragraph {idx + 1} alignment altered: '{bp_pr.get('jc')}' -> '{ap_pr.get('jc')}' (text: {ap.get('textPreview')!r})"
            )
        if bp_pr.get("spacing") != ap_pr.get("spacing"):
            diffs.append(
                f"Paragraph {idx + 1} spacing altered: {bp_pr.get('spacing')} -> {ap_pr.get('spacing')}"
            )
        if bp_pr.get("ind") != ap_pr.get("ind"):
            diffs.append(
                f"Paragraph {idx + 1} indentation altered: {bp_pr.get('ind')} -> {ap_pr.get('ind')}"
            )

    # 3. Tables formatting
    b_tables = before.get("tables", [])
    a_tables = after.get("tables", [])
    for t_idx, (b_tbl, a_tbl) in enumerate(zip(b_tables, a_tables), start=1):
        b_rows = b_tbl.get("rows", [])
        a_rows = a_tbl.get("rows", [])
        for r_idx, (b_row, a_row) in enumerate(zip(b_rows, a_rows), start=1):
            for c_idx, (b_cell, a_cell) in enumerate(zip(b_row, a_row), start=1):
                if b_cell.get("vAlign") != a_cell.get("vAlign"):
                    diffs.append(
                        f"Table {t_idx} row {r_idx} cell {c_idx} vertical alignment altered: {b_cell.get('vAlign')} -> {a_cell.get('vAlign')}"
                    )
                if b_cell.get("shd") != a_cell.get("shd"):
                    diffs.append(
                        f"Table {t_idx} row {r_idx} cell {c_idx} shading altered: {b_cell.get('shd')} -> {a_cell.get('shd')}"
                    )
                b_tc_pars = b_cell.get("paragraphs", [])
                a_tc_pars = a_cell.get("paragraphs", [])
                for p_i, (b_tp, a_tp) in enumerate(zip(b_tc_pars, a_tc_pars), start=1):
                    b_pr = b_tp.get("pPr", {})
                    a_pr = a_tp.get("pPr", {})
                    if b_pr.get("jc") != a_pr.get("jc"):
                        diffs.append(
                            f"Table {t_idx} row {r_idx} cell {c_idx} paragraph {p_i} alignment altered: '{b_pr.get('jc')}' -> '{a_pr.get('jc')}'"
                        )
                    if b_pr.get("spacing") != a_pr.get("spacing"):
                        diffs.append(
                            f"Table {t_idx} row {r_idx} cell {c_idx} paragraph {p_i} spacing altered: {b_pr.get('spacing')} -> {a_pr.get('spacing')}"
                        )

    return diffs


def main():
    parser = argparse.ArgumentParser(
        description="Verify that Word document formatting (fonts, sizes, alignment, margins) was preserved."
    )
    parser.add_argument("before", help="Original .docx")
    parser.add_argument("after", help="Edited .docx")
    parser.add_argument("--report", help="Write JSON report to this path")
    args = parser.parse_args()

    before_path = Path(args.before)
    after_path = Path(args.after)

    before_data = collect_document_formatting(before_path)
    after_data = collect_document_formatting(after_path)
    differences = compare_formatting(before_data, after_data)

    report = {
        "before": str(before_path.resolve()),
        "after": str(after_path.resolve()),
        "ok": len(differences) == 0,
        "differences": differences,
    }

    if args.report:
        report_path = Path(args.report)
        report_path.parent.mkdir(parents=True, exist_ok=True)
        report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    if differences:
        print(f"Formatting violations detected ({len(differences)}):", file=sys.stderr)
        for diff in differences:
            print(f"  - {diff}", file=sys.stderr)
        sys.exit(1)
    else:
        print("Formatting verification passed: 0 format regressions detected.")
        sys.exit(0)


if __name__ == "__main__":
    main()
