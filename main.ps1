while ($true) {
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host "         START GROOMING                 " -ForegroundColor Cyan
    Write-Host "========================================" -ForegroundColor Cyan

    

    # Display the menu
    Write-Host "[1]"  "ファイル一覧を作成したい（create-list.ps1）"
    Write-Host "[2]"  "ファイル一覧から対訳を生成したい（align-files.ps1）"
    Write-Host "`n"
    Write-Host "[q] 終了"
    Write-Host "----------------------------------------"

    $choice = Read-Host "Enter your choice (number or 'q')"

    if ($choice -eq 'q') {
        Write-Host "Exiting..." -ForegroundColor Green
        break
    }

    switch ($choice) {
        "1" { & "./create-list.ps1" }
        "2" { & "./align-files.ps1" }
        default { Write-Host "無効な選択です。" -ForegroundColor Red }
    }

    Write-Host "次の処理を準備しています…" -ForegroundColor Gray
    Start-Sleep -Seconds 2
}
