# Operation Schema

The operations file is JSON with a top-level `operations` array. Operations are
applied to a copied output file, never to the original template.

## DOCX

### `table-cell`

```json
{
  "type": "table-cell",
  "table": 1,
  "row": 2,
  "column": 3,
  "text": "Replacement text",
  "newline": "line-break"
}
```

Indexes are 1-based. `newline` is `line-break` by default or `paragraph`.

### `table-cell-by-text`

```json
{
  "type": "table-cell-by-text",
  "table": 1,
  "find": "Old label",
  "occurrence": 1,
  "text": "New label"
}
```

Omit `table` only when `find` is unique across all tables.

### `text-replace`

```json
{
  "type": "text-replace",
  "find": "Old paragraph text",
  "replace": "New paragraph text",
  "occurrence": 1,
  "wildcards": false
}
```

## XLSX/XLSM

### `xlsx-cell`

```json
{
  "type": "xlsx-cell",
  "sheet": "Sheet1",
  "cell": "B4",
  "value": "Replacement value"
}
```

Use a string beginning with `=` only when the user requests a formula. Do not
change the cell's style, number format, validation, or protection unless asked.

### `xlsx-cell-by-text`

```json
{
  "type": "xlsx-cell-by-text",
  "sheet": "Sheet1",
  "find": "Old label",
  "occurrence": 1,
  "value": "New label"
}
```

The operation targets the cell value, not its neighboring formatting.

## PPTX

### `pptx-text-by-shape`

```json
{
  "type": "pptx-text-by-shape",
  "slide": 1,
  "shape": 3,
  "find": "Old text",
  "replace": "New text"
}
```

Slide and shape indexes are 1-based. Preserve the text frame, paragraphs, runs,
shape geometry, and styling. If the replacement crosses multiple runs, inspect the
result and preserve run formatting as far as possible.

### `pptx-text-by-visible-text`

```json
{
  "type": "pptx-text-by-visible-text",
  "slide": 1,
  "find": "Old text",
  "replace": "New text",
  "occurrence": 1
}
```

Omit `slide` only when the text is unique across the presentation. Never use a
text replacement as permission to resize a shape or alter slide layout.
