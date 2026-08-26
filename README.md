# Office Template Editor

A Pi skill for making targeted edits to existing DOCX, XLSX/XLSM, and PPTX templates while preserving their original layout and formatting.

## Supported files

- DOCX: Microsoft Word desktop automation, with table-structure validation.
- XLSX/XLSM: template-preserving workbook edits with `openpyxl`; retain VBA for XLSM.
- PPTX: targeted edits to existing text frames and objects without replacing slides.

The original template is never edited in place. The skill saves a new output file and validates the relevant structure before delivery.

## Requirements

- DOCX: Windows, Microsoft Word, and PowerShell.
- XLSX/XLSM: Python and `openpyxl`; LibreOffice or Excel is recommended when formulas need recalculation.
- PPTX: Python and `python-pptx`; LibreOffice is recommended for visual rendering.
