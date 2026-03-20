<#
.SYNOPSIS
  Excelファイルからテキストブロックとプロパティを取得します。
  セル内の改行は {/} で表現します。
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)]
    [string]$Path,
    [Parameter(Mandatory=$true)]
    [object]$ExcelApp
)

$results = @()
$wb = $null

try {
    $wb = $ExcelApp.Workbooks.Open($Path, 0, $true) # 読み取り専用で開く

    foreach ($ws in $wb.Worksheets) {
        $usedRange = $ws.UsedRange
        if ($usedRange -and $usedRange.Count -gt 0) {
            # 1セルだけでも配列やスカラーで返るため調整
            $cells = $usedRange.Cells
            for ($r = 1; $r -le $usedRange.Rows.Count; $r++) {
                for ($c = 1; $c -le $usedRange.Columns.Count; $c++) {
                    $cell = $null
                    try {
                        $cell = $usedRange.Cells.Item($r, $c)
                        $val = $cell.Value2
                        if ($val -ne $null -and [string]$val -ne "") {
                            # .Text に改行が含まれる場合がある
                            $text = [string]$cell.Text
                            if ([string]::IsNullOrWhiteSpace($text)) {
                                $text = [string]$val
                            }
                            # セル内の改行を {/} に置換
                            $text = $text -replace "`r`n", "{/}"
                            $text = $text -replace "`n", "{/}"
                            $text = $text -replace "`r", "{/}"

                            $addr = $cell.Address($false, $false)
                            $prop = "$($ws.Name)!$addr"

                            $results += [pscustomobject]@{
                                Text = $text
                                Property = $prop
                            }
                        }
                    } catch {
                        # エラー無視
                    } finally {
                        if ($cell) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($cell) }
                    }
                }
            }
        }
    }
} finally {
    if ($wb) { $wb.Close($false) | Out-Null; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($wb) }
}

return , $results
