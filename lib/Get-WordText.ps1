<#
.SYNOPSIS
  Wordドキュメントからテキストブロックとプロパティの配列を取得します。
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)]
    [string]$Path,
    [Parameter(Mandatory=$true)]
    [object]$WordApp,
    [string]$CellJoiner = "`t",
    [bool]$KeepSlashOnlyLines = $false
)

# Constants
$wdWithInTable = 12

function Clean-WordText {
    param([string]$s)
    if ([string]::IsNullOrEmpty($s)) { return '' }
    $s = $s -replace "`r", ""
    $s = $s -replace "`a", ""
    $s = $s -replace "\f", ""
    $s = [Regex]::Replace($s, "[\x00-\x08\x0B\x0C\x0E-\x1F]", "")
    return $s.Trim()
}

function ShouldSkipLine {
    param([string]$Line, [bool]$KeepSlashOnlyLines)
    if ([string]::IsNullOrWhiteSpace($Line)) { return $true }
    if (-not $KeepSlashOnlyLines) {
        if ($Line -match '^\s*/\s*$') { return $true }
    }
    return $false
}

$results = @()
$processedTableStarts = New-Object 'System.Collections.Generic.HashSet[int]'

$doc = $null
try {
    $doc = $WordApp.Documents.Open($Path, $false, $true)

    $paras = $doc.Range().Paragraphs
    for ($i = 1; $i -le $paras.Count; $i++) {
        $p = $paras.Item($i)

        $withinTable = $p.Range.Information($wdWithInTable)
        if ($withinTable) {
            $tbl = $p.Range.Tables.Item(1)
            $tStart = $tbl.Range.Start
            if (-not $processedTableStarts.Contains($tStart)) {
                [void]$processedTableStarts.Add($tStart)

                foreach ($row in $tbl.Rows) {
                    $rowCells = $row.Cells
                    $cellsText = New-Object System.Collections.Generic.List[string]
                    for ($ci = 1; $ci -le $rowCells.Count; $ci++) {
                        $cell = $null
                        try {
                            $cell = $rowCells.Item($ci)
                            $ct = [string]$cell.Range.Text
                            $ct = Clean-WordText $ct
                            $cellsText.Add($ct) | Out-Null
                        }
                        catch {
                            $cellsText.Add("") | Out-Null
                        }
                        finally {
                            if ($cell) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($cell) }
                        }
                    }

                    $line = [string]::Join($CellJoiner, $cellsText)
                    if (-not (ShouldSkipLine -Line $line -KeepSlashOnlyLines $KeepSlashOnlyLines)) {
                        $results += [pscustomobject]@{
                            Text = $line
                            Property = "Table"
                        }
                    }
                }
            }
            if ($tbl) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($tbl) }
            continue
        }

        # 通常段落
        $text = [string]$p.Range.Text
        $text = Clean-WordText $text
        if (-not (ShouldSkipLine -Line $text -KeepSlashOnlyLines $KeepSlashOnlyLines)) {
            $results += [pscustomobject]@{
                Text = $text
                Property = "Paragraph"
            }
        }
    }
}
finally {
    if ($doc) { $doc.Close($false) | Out-Null; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($doc) }
}

return , $results
