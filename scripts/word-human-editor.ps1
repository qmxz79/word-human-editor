param(
    [Parameter(Mandatory = $true)]
    [string]$InputDocx,

    [Parameter(Mandatory = $true)]
    [string]$OutputDocx,

    [Parameter(Mandatory = $true)]
    [string]$OperationsJson,

    [switch]$Visible,
    [switch]$KeepWordOpen,
    [switch]$SkipStructureCheck,
    [string]$StructureReportPath,
    [switch]$SkipFormatCheck,
    [string]$FormattingReportPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# Ensure UTF-8 output encoding for proper terminal / JSON display
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8

function Resolve-ExistingPath([string]$PathValue) {
    return (Resolve-Path -LiteralPath $PathValue).Path
}

function Resolve-OutputPath([string]$PathValue) {
    $full = [System.IO.Path]::GetFullPath($PathValue)
    $parent = [System.IO.Path]::GetDirectoryName($full)
    if (-not [System.IO.Directory]::Exists($parent)) {
        [System.IO.Directory]::CreateDirectory($parent) | Out-Null
    }
    return $full
}

function Get-OptionalProperty($ObjectValue, [string]$Name, $DefaultValue) {
    if ($ObjectValue.PSObject.Properties.Name -contains $Name) {
        return $ObjectValue.$Name
    }
    return $DefaultValue
}

function Get-Operations([string]$JsonPath) {
    $raw = [System.IO.File]::ReadAllText($JsonPath, [System.Text.Encoding]::UTF8)
    $parsed = $raw | ConvertFrom-Json
    if ($parsed.PSObject.Properties.Name -contains "operations") {
        return @($parsed.operations)
    }
    return @($parsed)
}

function Get-CellText($Cell) {
    $r = $Cell.Range.Duplicate
    $r.End = $r.End - 1
    return $r.Text
}

function Lock-TableGeometry($Table) {
    # Leave table layout property intact to avoid mutating template tblLayout XML
}

function Get-RangeFormatSnapshot($Range) {
    $font = $Range.Font
    $pFormat = $Range.ParagraphFormat

    $nameFarEast = $null
    $nameAscii = $null
    $nameOther = $null
    $name = $null
    $size = $null
    $bold = $null
    $italic = $null
    $underline = $null
    $color = $null
    $highlight = $null
    $alignment = $null
    $lineSpacing = $null
    $lineSpacingRule = $null
    $spaceBefore = $null
    $spaceAfter = $null

    try { $nameFarEast = $font.NameFarEast } catch {}
    try { $nameAscii = $font.NameAscii } catch {}
    try { $nameOther = $font.NameOther } catch {}
    try { $name = $font.Name } catch {}
    try { $size = $font.Size } catch {}
    try { $bold = $font.Bold } catch {}
    try { $italic = $font.Italic } catch {}
    try { $underline = $font.Underline } catch {}
    try { $color = $font.Color } catch {}
    try { $highlight = $Range.HighlightColorIndex } catch {}

    try { $alignment = $pFormat.Alignment } catch {}
    try { $lineSpacing = $pFormat.LineSpacing } catch {}
    try { $lineSpacingRule = $pFormat.LineSpacingRule } catch {}
    try { $spaceBefore = $pFormat.SpaceBefore } catch {}
    try { $spaceAfter = $pFormat.SpaceAfter } catch {}

    return [PSCustomObject]@{
        NameFarEast         = $nameFarEast
        NameAscii           = $nameAscii
        NameOther           = $nameOther
        Name                = $name
        Size                = $size
        Bold                = $bold
        Italic              = $italic
        Underline           = $underline
        Color               = $color
        HighlightColorIndex = $highlight
        Alignment           = $alignment
        LineSpacing         = $lineSpacing
        LineSpacingRule     = $lineSpacingRule
        SpaceBefore         = $spaceBefore
        SpaceAfter          = $spaceAfter
    }
}

function Apply-RangeFormatSnapshot($Range, $Snapshot) {
    if ($null -eq $Snapshot) { return }

    # Apply font properties without overriding unless valid
    try {
        # Word wdUndefined = 9999999
        if ($Snapshot.NameFarEast) {
            $Range.Font.NameFarEast = $Snapshot.NameFarEast
        } elseif ($Snapshot.Name) {
            $Range.Font.NameFarEast = $Snapshot.Name
        }

        if ($Snapshot.NameAscii) {
            $Range.Font.NameAscii = $Snapshot.NameAscii
        } elseif ($Snapshot.Name) {
            $Range.Font.NameAscii = $Snapshot.Name
        }

        if ($Snapshot.NameOther) {
            $Range.Font.NameOther = $Snapshot.NameOther
        }

        if ($Snapshot.Name) {
            $Range.Font.Name = $Snapshot.Name
        }

        if ($Snapshot.Size -and $Snapshot.Size -ne 9999999) {
            $Range.Font.Size = $Snapshot.Size
        }

        if ($null -ne $Snapshot.Bold -and $Snapshot.Bold -ne 9999999) {
            $Range.Font.Bold = $Snapshot.Bold
        }

        if ($null -ne $Snapshot.Italic -and $Snapshot.Italic -ne 9999999) {
            $Range.Font.Italic = $Snapshot.Italic
        }

        if ($null -ne $Snapshot.Underline -and $Snapshot.Underline -ne 9999999) {
            $Range.Font.Underline = $Snapshot.Underline
        }

        if ($Snapshot.Color) {
            $Range.Font.Color = $Snapshot.Color
        }

        if ($null -ne $Snapshot.HighlightColorIndex -and $Snapshot.HighlightColorIndex -ne 9999999) {
            $Range.HighlightColorIndex = $Snapshot.HighlightColorIndex
        }
    } catch {}

    # Apply paragraph properties
    try {
        if ($null -ne $Snapshot.Alignment -and $Snapshot.Alignment -ne 9999999) {
            $Range.ParagraphFormat.Alignment = $Snapshot.Alignment
        }
        if ($null -ne $Snapshot.LineSpacingRule -and $Snapshot.LineSpacingRule -ne 9999999) {
            $Range.ParagraphFormat.LineSpacingRule = $Snapshot.LineSpacingRule
        }
        if ($null -ne $Snapshot.LineSpacing -and $Snapshot.LineSpacing -ne 9999999) {
            $Range.ParagraphFormat.LineSpacing = $Snapshot.LineSpacing
        }
        if ($null -ne $Snapshot.SpaceBefore -and $Snapshot.SpaceBefore -ne 9999999) {
            $Range.ParagraphFormat.SpaceBefore = $Snapshot.SpaceBefore
        }
        if ($null -ne $Snapshot.SpaceAfter -and $Snapshot.SpaceAfter -ne 9999999) {
            $Range.ParagraphFormat.SpaceAfter = $Snapshot.SpaceAfter
        }
    } catch {}
}

function Set-CellTextLikeTyping($Word, $Cell, [string]$Text, [string]$NewlineMode) {
    $r = $Cell.Range.Duplicate
    $r.End = $r.End - 1

    # Snapshot existing formatting before touching cell content
    $snapshot = Get-RangeFormatSnapshot $r

    $textToType = $Text
    if ($NewlineMode -eq "paragraph") {
        $textToType = $textToType -replace "`r`n|`n|`r", [string][char]13
    } else {
        $textToType = $textToType -replace "`r`n|`n|`r", [string][char]11
    }

    $r.Select()
    if ($textToType.Length -eq 0) {
        $Word.Selection.Delete() | Out-Null
    } else {
        $Word.Selection.TypeText($textToType)
    }

    # Re-acquire the newly typed range and re-assert format snapshot
    $newRange = $Cell.Range.Duplicate
    $newRange.End = $newRange.End - 1
    Apply-RangeFormatSnapshot $newRange $snapshot
}

function Apply-TableCellOperation($Word, $Doc, $Op, [int]$Index) {
    $tableIndex = [int]$Op.table
    $rowIndex = [int]$Op.row
    $columnIndex = [int]$Op.column
    $newlineMode = [string](Get-OptionalProperty $Op "newline" "line-break")
    if ($newlineMode -notin @("line-break", "paragraph")) {
        throw "Operation $Index has unsupported newline mode '$newlineMode'. Use line-break or paragraph."
    }

    $table = $Doc.Tables.Item($tableIndex)
    Lock-TableGeometry $table
    $cell = $table.Cell($rowIndex, $columnIndex)
    $oldText = Get-CellText $cell
    Set-CellTextLikeTyping $Word $cell ([string]$Op.text) $newlineMode

    return [PSCustomObject]@{
        index = $Index
        type = "table-cell"
        table = $tableIndex
        row = $rowIndex
        column = $columnIndex
        oldText = $oldText
        newText = [string]$Op.text
    }
}

function Apply-TextReplaceOperation($Word, $Doc, $Op, [int]$Index) {
    $findText = [string]$Op.find
    $replaceText = [string]$Op.replace
    $occurrence = [int](Get-OptionalProperty $Op "occurrence" 0)
    $wildcards = [bool](Get-OptionalProperty $Op "wildcards" $false)

    $range = $Doc.Content
    $find = $range.Find
    $find.ClearFormatting()
    $find.Replacement.ClearFormatting()
    $find.Forward = $true
    $find.Wrap = 0 # wdFindStop = 0: stop at end of range
    $find.MatchWildcards = $wildcards

    $matches = 0
    $matchIndex = 0

    while ($find.Execute($findText)) {
        $matchIndex += 1
        if ($occurrence -eq 0 -or $occurrence -eq $matchIndex) {
            # Capture exact formatting snapshot of the matched text
            $snapshot = Get-RangeFormatSnapshot $range

            # Replace text and re-enforce the exact formatting
            $range.Text = $replaceText
            Apply-RangeFormatSnapshot $range $snapshot
            $matches += 1

            # Move past replacement to prevent re-matching
            $range.Collapse(0) # wdCollapseEnd = 0

            if ($occurrence -gt 0) {
                break
            }
        } else {
            $range.Collapse(0)
        }
    }

    return [PSCustomObject]@{
        index = $Index
        type = "text-replace"
        find = $findText
        newText = $replaceText
        occurrence = $occurrence
        matched = ($matches -gt 0)
    }
}

function Apply-TableCellByTextOperation($Word, $Doc, $Op, [int]$Index) {
    $findText = [string]$Op.find
    $tableRaw = Get-OptionalProperty $Op "table" $null
    $tableFilter = $null
    if ($null -ne $tableRaw) {
        $tableFilter = [int]$tableRaw
    }
    $occurrence = [int](Get-OptionalProperty $Op "occurrence" 1)
    $newlineMode = [string](Get-OptionalProperty $Op "newline" "line-break")
    if ($newlineMode -notin @("line-break", "paragraph")) {
        throw "Operation $Index has unsupported newline mode '$newlineMode'. Use line-break or paragraph."
    }

    $seen = 0
    for ($t = 1; $t -le $Doc.Tables.Count; $t++) {
        if ($null -ne $tableFilter -and $t -ne $tableFilter) {
            continue
        }
        $table = $Doc.Tables.Item($t)
        Lock-TableGeometry $table
        for ($r = 1; $r -le $table.Rows.Count; $r++) {
            for ($c = 1; $c -le $table.Columns.Count; $c++) {
                try {
                    $cell = $table.Cell($r, $c)
                } catch {
                    continue
                }
                $oldText = Get-CellText $cell
                if ($oldText -like "*$findText*") {
                    $seen += 1
                    if ($seen -eq $occurrence) {
                        Set-CellTextLikeTyping $Word $cell ([string]$Op.text) $newlineMode
                        return [PSCustomObject]@{
                            index = $Index
                            type = "table-cell-by-text"
                            table = $t
                            row = $r
                            column = $c
                            find = $findText
                            oldText = $oldText
                            newText = [string]$Op.text
                        }
                    }
                }
            }
        }
    }
    throw "Operation $Index could not find matching table cell text '$findText'."
}

$inputPath = Resolve-ExistingPath $InputDocx
$operationsPath = Resolve-ExistingPath $OperationsJson
$outputPath = Resolve-OutputPath $OutputDocx

if ([System.IO.Path]::GetExtension($inputPath).ToLowerInvariant() -ne ".docx") {
    throw "InputDocx must be a .docx file."
}
if ($inputPath -eq $outputPath) {
    throw "InputDocx and OutputDocx must be different paths."
}

Copy-Item -LiteralPath $inputPath -Destination $outputPath -Force
$operations = @(Get-Operations $operationsPath)  # force array
if ($operations.Count -eq 0) {
    throw "No operations found in $operationsPath."
}

$word = $null
$doc = $null
$logs = New-Object System.Collections.Generic.List[object]

try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = [bool]$Visible
    $word.DisplayAlerts = 0
    # Disable smart-quote autocorrect so Chinese curly quotes keep their direction
    $word.Options.AutoFormatAsYouTypeReplaceQuotes = $false
    $word.Options.AutoFormatReplaceQuotes = $false
    $doc = $word.Documents.Open($outputPath)

    # Lock geometry across all existing tables
    for ($t = 1; $t -le $doc.Tables.Count; $t++) {
        try {
            Lock-TableGeometry $doc.Tables.Item($t)
        } catch {}
    }

    for ($i = 0; $i -lt $operations.Count; $i++) {
        $op = $operations[$i]
        $opIndex = $i + 1
        switch ([string]$op.type) {
            "text-replace" {
                $logs.Add((Apply-TextReplaceOperation $word $doc $op $opIndex))
            }
            "table-cell" {
                $logs.Add((Apply-TableCellOperation $word $doc $op $opIndex))
            }
            "table-cell-by-text" {
                $logs.Add((Apply-TableCellByTextOperation $word $doc $op $opIndex))
            }
            default {
                throw "Operation $opIndex has unsupported type '$($op.type)'."
            }
        }
    }

    $doc.Save()
    $doc.Close()
    $doc = $null
} finally {
    if ($null -ne $doc) {
        try { $doc.Close($false) | Out-Null } catch {}
    }
    if ($null -ne $word -and -not $KeepWordOpen) {
        try { $word.Quit() | Out-Null } catch {}
    }
    if ($null -ne $doc) {
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) | Out-Null
    }
    if ($null -ne $word -and -not $KeepWordOpen) {
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

$result = [PSCustomObject]@{
    input = $inputPath
    output = $outputPath
    operationsApplied = $logs.Count
    operations = $logs
}

if (-not $SkipStructureCheck) {
    $validator = Join-Path $PSScriptRoot "validate-docx-tables.py"
    if (Test-Path -LiteralPath $validator) {
        if (-not $StructureReportPath) {
            $StructureReportPath = [System.IO.Path]::ChangeExtension($outputPath, ".table-structure.json")
        }
        python $validator $inputPath $outputPath --report $StructureReportPath | Out-Null
        if ($LASTEXITCODE -ne 0) {
            throw "Table structure validation failed. See $StructureReportPath."
        }
        $result | Add-Member -NotePropertyName structureReport -NotePropertyValue ([System.IO.Path]::GetFullPath($StructureReportPath))
    }
}

if (-not $SkipFormatCheck) {
    $formatValidator = Join-Path $PSScriptRoot "validate-docx-formatting.py"
    if (Test-Path -LiteralPath $formatValidator) {
        if (-not $FormattingReportPath) {
            $FormattingReportPath = [System.IO.Path]::ChangeExtension($outputPath, ".formatting-report.json")
        }
        python $formatValidator $inputPath $outputPath --report $FormattingReportPath | Out-Null
        if ($LASTEXITCODE -ne 0) {
            throw "Formatting invariant validation failed. See $FormattingReportPath."
        }
        $result | Add-Member -NotePropertyName formattingReport -NotePropertyValue ([System.IO.Path]::GetFullPath($FormattingReportPath))
    }
}

$result | ConvertTo-Json -Depth 8
