---
name: word-human-editor
description: Edit existing DOCX, XLSX/XLSM, and PPTX templates while preserving their original layout, styles, formulas, tables, merged cells, slide geometry, and text formatting. Use when the user provides an Office template and asks to fill, replace, or update content. Make only requested changes and always save a new output file; do not redesign or rebuild the template.
---

# Office Template Editor

Use this skill for layout-sensitive edits to existing Word, Excel, and PowerPoint
files. Treat the supplied file as the source of truth. Never rebuild a template
from scratch, apply a new global style, or change layout merely to make editing
easier.

## Non-negotiable rules

- Never edit the original in place. Copy it to the requested output path first.
- Change only the requested text, values, formulas, or explicitly requested objects.
- Preserve fonts, sizes, colors, borders, fills, alignment, number formats, formulas,
  merged cells, row heights, column widths, slide size, theme, masters, animations,
  notes, and object positions unless the user asks for a change.
- Do not silently insert/delete rows, columns, sheets, slides, shapes, or paragraphs.
- Do not use pandas for editing an existing Excel template; it commonly loses workbook
  formatting and features. Do not use `python-docx` to rebuild a layout-sensitive DOCX.
- If a requested value does not fit, report it and ask before changing font size,
  wrapping, row height, column width, or shape geometry.

## Workflow

1. Identify the file type and exact edit targets. Prefer sheet/cell addresses for
   Excel, slide/shape or visible-text targets for PowerPoint, and 1-based table,
   row, and column positions or visible-text targets for Word.
2. Inspect the template before editing. Record relevant sheet/slide/table counts,
   merged regions, dimensions, and target formatting.
3. Create an operations JSON file when there are multiple edits.
4. Copy the template to a new output path and apply the smallest possible edit.
5. Validate the output structure and formatting invariants. For DOCX use both
   `scripts/validate-docx-tables.py` (table framework & geometry) and
   `scripts/validate-docx-formatting.py` (paragraph alignments, spacing, fonts, margins);
   for XLSX/XLSM and PPTX use `scripts/validate-office-structure.py`.
6. For PPTX and visually important XLSX/DOCX files, render or open the output and
   inspect the affected pages/slides/sheets for overflow, clipping, or layout drift.
7. Deliver only after validation passes. If structure or visual checks fail, stop and
   report the failure instead of silently repairing the template.

## File-specific editing

### DOCX

Use Microsoft Word desktop automation through `scripts/word-human-editor.ps1`.
This preserves Word's own run formatting, paragraph spacing, table borders, merged
cells, and layout. Use `table-cell-by-text` when merged cells make coordinates
ambiguous. Keep the existing DOCX structure validator in the workflow.

### XLSX and XLSM

Use `openpyxl.load_workbook` on a copy, with `keep_vba=True` for `.xlsm`. Edit only
specified cells, formulas, comments, or existing worksheet objects. Preserve workbook
calculation settings, defined names, merged cells, widths, heights, hidden state,
freeze panes, data validation, conditional formatting, charts, and print settings.
Do not save a `data_only=True` workbook. For formula changes, recalculate with the
available Excel/LibreOffice workflow and check for formula errors. For unsupported
features or macro-heavy workbooks, use desktop Excel automation or report the limit.

### PPTX

Use the existing presentation as the base. Modify text inside existing text frames
and existing runs where possible; preserve shape IDs, positions, sizes, rotations,
fill/line settings, theme fonts, masters, layouts, speaker notes, and slide order.
Do not replace a slide with a newly generated slide. If a text replacement changes
line wrapping or overflows a text box, report it and ask before resizing or changing
font formatting. Render affected slides for visual QA when layout matters.

## Validation

A successful library save is not enough. Compare the input and output package and
confirm that requested content changed while unrelated structure stayed stable.
Use `scripts/validate-office-structure.py` for XLSX/XLSM/PPTX package-level checks
and the DOCX table validator for Word tables. A validator pass does not prove visual
fidelity; visual inspection remains required for layout-sensitive changes.

## Operation JSON

Use one operations file for repeatable edits. The complete operation schema is in
`references/operation-schema.md`.

Paragraph text replacement (find & replace in the whole document body, including table cells):

```json
{
  "operations": [
    {
      "type": "text-replace",
      "find": "本人XXX（身份证号码：XXXXXXXXXXXXXXXXXX）",
      "replace": "本人窦锡彬（身份证号码：452724197811044055）"
    }
  ]
}
```

Optional fields:

- `occurrence`: positive integer to replace only the Nth match (default 0 = replace all).
- `wildcards`: `true` to enable Word wildcard find (`(山|川)海` etc.), default `false`.

The replaced text inherits the formatting of the original text (font, size, bold, etc.);
paragraph alignment and spacing are untouched. Smart-quote autocorrect is disabled
automatically so Chinese curly quotes (`` “ ” ``) keep their direction.

Direct cell replacement:

```json
{
  "operations": [
    {
      "type": "table-cell",
      "table": 1,
      "row": 2,
      "column": 3,
      "text": "Replacement text"
    }
  ]
}
```

Find a table cell by existing text:

```json
{
  "operations": [
    {
      "type": "table-cell-by-text",
      "table": 1,
      "find": "Old label",
      "occurrence": 1,
      "text": "New label"
    }
  ]
}
```

Indexes are 1-based. Omit `table` for `table-cell-by-text` only when the target
text is unique enough across all tables.

Optional `newline` values:

- `line-break` default: convert newlines to manual line breaks inside the cell.
- `paragraph`: convert newlines to Word paragraph breaks.

## XLSX/PPTX examples

For Excel, use the existing workbook as the base:

```python
from openpyxl import load_workbook

wb = load_workbook(input_path, keep_vba=input_path.lower().endswith('.xlsm'))
ws = wb['Sheet1']
ws['B4'] = 'Requested value'  # changes the value; existing cell style remains
wb.save(output_path)
```

For PowerPoint, edit an existing shape rather than creating a replacement slide:

```python
from pptx import Presentation

prs = Presentation(input_path)
for shape in prs.slides[0].shapes:
    if getattr(shape, 'has_text_frame', False) and 'Old text' in shape.text:
        shape.text_frame.paragraphs[0].runs[0].text = 'New text'
prs.save(output_path)
```

These are minimal examples only. Inspect the target first and preserve all other
runs, paragraphs, shapes, and presentation properties.

## Commands

From the skill folder or copied project folder:

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\word-human-editor.ps1 `
  -InputDocx C:\path\input.docx `
  -OutputDocx C:\path\edited.docx `
  -OperationsJson C:\path\operations.json
```

Add `-Visible` when a visible Word window is useful for diagnosing behavior.
Avoid `-SkipStructureCheck` unless Word editing succeeded and a separate check
will be run immediately after.

Validate only:

```powershell
# Table structure & geometry check
python .\scripts\validate-docx-tables.py C:\path\input.docx C:\path\edited.docx --report C:\path\report.json

# Formatting invariant check (fonts, sizes, alignment, margins)
python .\scripts\validate-docx-formatting.py C:\path\input.docx C:\path\edited.docx --report C:\path\format-report.json
```

## Guardrails

- Never edit the original file in place.
- Do not use this skill for document redesign or table resizing.
- If direct row/column addressing is confused by merged cells, switch to
  `table-cell-by-text`.
- Treat a failed structure report as a blocker unless the user explicitly accepts
  a table-framework change.
- This skill preserves formatting by using Word's own typing behavior. It is
  strongest for cells with consistent formatting and weaker for cells that mix
  many runs/styles inside one target cell.

