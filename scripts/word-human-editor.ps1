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
    [string]$StructureReportPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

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

function Set-CellTextLikeTyping($Word, $Cell, [string]$Text, [string]$NewlineMode) {
    $r = $Cell.Range.Duplicate
    $r.End = $r.End - 1
    $r.Select()

    $textToType = $Text
    if ($NewlineMode -eq "paragraph") {
        $textToType = $textToType -replace "`r`n|`n|`r", [string][char]13
    } else {
        $textToType = $textToType -replace "`r`n|`n|`r", [string][char]11
    }

    if ($textToType.Length -eq 0) {
        $Word.Selection.Delete() | Out-Null
    } else {
        $Word.Selection.TypeText($textToType)
    }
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

    $range = $Doc.Content
    $find = $range.Find
    $find.ClearFormatting()
    $find.Replacement.ClearFormatting()
    $find.Text = $findText
    $find.Replacement.Text = $replaceText
    $find.Forward = $true
    $find.Wrap = 1
    $find.MatchWildcards = [bool](Get-OptionalProperty $Op "wildcards" $false)

    $matches = 0
    if ($occurrence -gt 0) {
        # Replace only the Nth occurrence: find one at a time until the target.
        for ($n = 1; $n -le $occurrence; $n++) {
            $found = $find.Execute($findText, $false, $false, $find.MatchWildcards, $false, $false, $true, 1, $false)
            if (-not $found) { break }
            $matches += 1
            if ($n -eq $occurrence) {
                $find.Execute($findText, $false, $false, $find.MatchWildcards, $false, $false, $true, 1, $false, $replaceText, 2)
            }
        }
    } else {
        [void]$find.Execute($findText, $false, $false, $find.MatchWildcards, $false, $false, $true, 1, $false, $replaceText, 2)
        $matches = 1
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
$operations = @(Get-Operations $operationsPath)  # force array: PowerShell unrolls single-element function output to scalar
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
    # ponytail: disable smart-quote autocorrect so Chinese curly quotes keep their direction
    $word.Options.AutoFormatAsYouTypeReplaceQuotes = $false
    $word.Options.AutoFormatReplaceQuotes = $false
    $doc = $word.Documents.Open($outputPath)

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

$result | ConvertTo-Json -Depth 8
