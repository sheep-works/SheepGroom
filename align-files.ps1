<#
.SYNOPSIS
  Files.xlsx の INPUT シートを読み込み、指定された原文・訳文の抽出・アラインを行います。
#>

[CmdletBinding()]
param(
    [string]$InputFile = ".\Files.xlsx"
)

$inputFileAbs = Join-Path (Get-Location).Path $InputFile
if (-not (Test-Path -LiteralPath $inputFileAbs)) {
    Write-Error "入力ファイルが見つかりません: $inputFileAbs"
    exit
}

$libDir = Join-Path (Get-Location).Path "lib"
$getWordPath = Join-Path $libDir "Get-WordText.ps1"
$getExcelPath = Join-Path $libDir "Get-ExcelText.ps1"
$getPptxPath = Join-Path $libDir "Get-PptxText.ps1"

# === アプリケーション起動 ===
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

$ppt = New-Object -ComObject PowerPoint.Application
# PowerPoint は Visible じゃないとエラーになることがあるが、Windowなし(msoFalse)で開くようスクリプト側で指定済み

$wb = $null

try {
    $wb = $excel.Workbooks.Open($inputFileAbs)
    $wsInput = $wb.Worksheets.Item("INPUT")
    if (-not $wsInput) {
        throw "INPUTシートが見つかりません。"
    }

    # 注意列のヘッダー追加
    $wsInput.Cells.Item(1, 3).Value2 = "注意"
    $wsInput.Cells.Item(1, 3).Font.Bold = $true

    $lastRow = $wsInput.Cells.SpecialCells(11).Row # xlCellTypeLastCell = 11

    # 行ごとに処理
    for ($r = 2; $r -le $lastRow; $r++) {
        $srcVal = $wsInput.Cells.Item($r, 1).Value2
        $tgtVal = $wsInput.Cells.Item($r, 2).Value2

        if ([string]::IsNullOrWhiteSpace($srcVal)) {
            continue
        }

        # フルパス化
        $srcPath = $srcVal
        $tgtPath = $tgtVal
        if (-not [System.IO.Path]::IsPathRooted($srcPath)) {
            $srcPath = Join-Path (Get-Location).Path $srcPath
        }
        if (-not [string]::IsNullOrWhiteSpace($tgtPath) -and -not [System.IO.Path]::IsPathRooted($tgtPath)) {
            $tgtPath = Join-Path (Get-Location).Path $tgtPath
        }

        if (-not (Test-Path -LiteralPath $srcPath)) {
            Write-Host "原文ファイルが見つかりません: $srcPath" -ForegroundColor Red
            continue
        }

        $extension = [System.IO.Path]::GetExtension($srcPath).ToLower()
        $srcData = @()
        $tgtData = @()

        Write-Host "処理中: $([System.IO.Path]::GetFileName($srcPath))" -ForegroundColor Cyan

        # === 抽出処理 ===
        if ($extension -match "\.docx?$") {
            $srcData = & $getWordPath -Path $srcPath -WordApp $word
            if ($tgtPath -and (Test-Path -LiteralPath $tgtPath)) {
                $tgtData = & $getWordPath -Path $tgtPath -WordApp $word
            }
        }
        elseif ($extension -match "\.xlsx?$") {
            $srcData = & $getExcelPath -Path $srcPath -ExcelApp $excel
            if ($tgtPath -and (Test-Path -LiteralPath $tgtPath)) {
                $tgtData = & $getExcelPath -Path $tgtPath -ExcelApp $excel
            }
        }
        elseif ($extension -match "\.pptx?$") {
            $srcData = & $getPptxPath -Path $srcPath -PptApp $ppt
            if ($tgtPath -and (Test-Path -LiteralPath $tgtPath)) {
                $tgtData = & $getPptxPath -Path $tgtPath -PptApp $ppt
            }
        }
        else {
            Write-Host "未対応の拡張子です: $extension" -ForegroundColor Yellow
            continue
        }

        # === 要素数のチェックと警告書き込み ===
        if ($srcData.Count -ne $tgtData.Count) {
            $warnMsg = "要素数が異なります (原文: $($srcData.Count), 訳文: $($tgtData.Count))"
            $wsInput.Cells.Item($r, 3).Value2 = $warnMsg
            $wsInput.Cells.Item($r, 3).Font.Color = 255 # 赤色
            Write-Host "警告: $warnMsg" -ForegroundColor Yellow
        }
        else {
            $wsInput.Cells.Item($r, 3).Value2 = "" # クリア
        }

        # === シートへの書き込み ===
        $sheetName = [System.IO.Path]::GetFileName($srcPath)
        
        # Excelシート名で使えない文字を置換
        $sheetName = $sheetName -replace '[:\\/?*\[\]]', '_'

        # シート名が31文字を超えないように制限
        if ($sheetName.Length -gt 31) {
            $sheetName = $sheetName.Substring(0, 31)
        }

        # 同名シートがあれば削除（何回も実行したときのため）
        foreach ($sh in $wb.Worksheets) {
            if ($sh.Name -eq $sheetName) {
                $sh.Delete()
                break
            }
        }

        $wsNew = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $wb.Worksheets.Item($wb.Worksheets.Count))
        $wsNew.Name = $sheetName

        # ヘッダー
        $wsNew.Cells.Item(1, 1).Value2 = "原文"
        $wsNew.Cells.Item(1, 2).Value2 = "原文プロパティ"
        $wsNew.Cells.Item(1, 3).Value2 = "訳文"
        $wsNew.Cells.Item(1, 4).Value2 = "訳文プロパティ"
        $wsNew.Range("A1:D1").Font.Bold = $true
        $wsNew.Range("A:D").NumberFormat = "@" # 文字列フォーマット

        $maxRows = [Math]::Max($srcData.Count, $tgtData.Count)
        $startRow = 2

        # 1行ずつ追記（データが多いと遅くなるため、必要であれば配列代入で高速化）
        # ただし数千行なら許容範囲、エラー制御のためループにする
        for ($i = 0; $i -lt $maxRows; $i++) {
            if ($i -lt $srcData.Count) {
                $wsNew.Cells.Item($startRow + $i, 1).Value2 = $srcData[$i].Text
                $wsNew.Cells.Item($startRow + $i, 2).Value2 = $srcData[$i].Property
            }
            if ($i -lt $tgtData.Count) {
                $wsNew.Cells.Item($startRow + $i, 3).Value2 = $tgtData[$i].Text
                $wsNew.Cells.Item($startRow + $i, 4).Value2 = $tgtData[$i].Property
            }
        }

        $wsNew.Columns.Item(1).ColumnWidth = 40
        $wsNew.Columns.Item(2).ColumnWidth = 15
        $wsNew.Columns.Item(3).ColumnWidth = 40
        $wsNew.Columns.Item(4).ColumnWidth = 15
        $wsNew.Columns.Item(1).WrapText = $true
        $wsNew.Columns.Item(3).WrapText = $true

        Write-Host "シート [$sheetName] を作成しました。" -ForegroundColor Green
    }

    # 上書き保存
    $wb.Save()
    Write-Host "すべての処理が完了し、Files.xlsx を保存しました。" -ForegroundColor Cyan

}
catch {
    Write-Error "実行中にエラーが発生しました: $_"
}
finally {
    if ($wb) { $wb.Close($false) | Out-Null; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($wb) }
    if ($word) { $word.Quit() | Out-Null; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
    if ($excel) { $excel.Quit() | Out-Null; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }
    if ($ppt) { $ppt.Quit() | Out-Null; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
