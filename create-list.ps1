<#
.SYNOPSIS
  カレントディレクトリに Files.xlsx を作成し、指定ディレクトリにあるOfficeファイルを列挙します。

.PARAMETER DataDir
  対象のファイルが格納されているディレクトリ（既定：./data）
#>

[CmdletBinding()]
param(
    [string]$DataDir = ".\data"
)

$outputFile = Join-Path (Get-Location).Path "Files.xlsx"

# Files.xlsx が存在する場合、上書き確認
if (Test-Path -LiteralPath $outputFile) {
    Write-Host "Files.xlsx が既に存在します。上書きしますか？ (y/n)" -ForegroundColor Yellow
    $response = Read-Host
    if ($response -notmatch "^y(es)?$") {
        Write-Host "処理を中断しました。"
        exit
    }
}

# ターゲットディレクトリのチェック
if (-not (Test-Path -LiteralPath $DataDir -PathType Container)) {
    Write-Error "ディレクトリが存在しません: $DataDir"
    exit
}

# Officeファイルの列挙
# .doc, .docx, .xls, .xlsx, .ppt, .pptx など
$extensions = @(".doc", ".docx", ".xls", ".xlsx", ".ppt", ".pptx")

$files = Get-ChildItem -Path $DataDir -File | Where-Object { $extensions -contains $_.Extension } | Sort-Object Name

# Excel操作
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

try {
    $wb = $excel.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $ws.Name = "INPUT"

    # ヘッダー追加
    $ws.Cells.Item(1, 1).Value2 = "原文ファイル"
    $ws.Cells.Item(1, 2).Value2 = "訳文ファイル"
    $ws.Rows.Item(1).Font.Bold = $true

    # ファイル名をA列に書き込み・色付け
    $row = 2
    foreach ($file in $files) {
        $cell = $ws.Cells.Item($row, 1)
        # ファイル名を相対またはファイル名のみで書くか？
        # 要件「A列のファイル名を順に確認し...」：パス付きで書いておくと扱いやすいが、まずは名前のみにして、./data から読む仕様にしますか？
        # 後続処理のためにパス(あるいは相対パス)を書き込む方が親切。ここではフルパスか相対かを考えるが、とりあえずファイル名を書き込む
        $cell.Value2 = $file.FullName
        
        # 拡張子ごとの背景色
        # Word: 青(RGB: 189, 215, 238 等) ColorIndex 33 (Light Blue)
        # Excel: 緑(RGB: 198, 224, 180 等) ColorIndex 35 (Light Green)
        # PowerPoint: ピンク(RGB: 244, 176, 132 等) ColorIndex 38 (Rose)
        if ($file.Extension -match "\.docx?$") {
            # VbBlue/LightBlue 近似
            $cell.Interior.Color = 16766156 # RGB(204, 229, 255) : 少し薄い青
        } elseif ($file.Extension -match "\.xlsx?$") {
            $cell.Interior.Color = 13434828 # RGB(204, 255, 204) : 薄い緑
        } elseif ($file.Extension -match "\.pptx?$") {
            $cell.Interior.Color = 16764159 # RGB(255, 204, 255) : 薄いピンク
        }

        $row++
    }

    $ws.Columns.Item(1).ColumnWidth = 80
    $ws.Columns.Item(2).ColumnWidth = 80

    # 作成が終わったら保存
    $wb.SaveAs($outputFile, 51) # 51 = xlOpenXMLWorkbook (.xlsx)
    Write-Host "Files.xlsx を作成しました。" -ForegroundColor Green
    Write-Host "Files.xlsx を開き、INPUT シートのA列（原文）に対するB列（訳文）を手動で横に並べ替えて保存してください。" -ForegroundColor Cyan

} catch {
    Write-Error "Excel の操作中にエラーが発生しました: $_"
} finally {
    if ($wb) { $wb.Close($false) | Out-Null; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($wb) }
    if ($ws) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($ws) }
    if ($excel) { $excel.Quit() | Out-Null; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
