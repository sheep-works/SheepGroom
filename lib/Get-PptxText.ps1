<#
.SYNOPSIS
  PowerPointファイルからテキストとプロパティを取得します。
  スライド内の全テキストを1つのブロックとし、フレーム内の改行は {/}、フレームの区切れ目は {|} で表現します。
  ノートも同様に抽出します。
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)]
    [string]$Path,
    [Parameter(Mandatory=$true)]
    [object]$PptApp
)

$results = @()
$pr = $null

try {
    # msoFalse = 0, msoTrue = -1
    $pr = $PptApp.Presentations.Open($Path, -1, 0, 0) # 読み取り専用, ウィンドウなし

    for ($i = 1; $i -le $pr.Slides.Count; $i++) {
        $slide = $pr.Slides.Item($i)
        
        # スライド内のテキストを収集
        $slideTexts = New-Object System.Collections.Generic.List[string]
        
        foreach ($shape in $slide.Shapes) {
            # TextFrame2 を持つならテキストあり (msoTrue = -1)
            # PowerShellのCOMオブジェクトのプロパティアクセスでエラーになることがあるためtry-catch
            try {
                if ($shape.HasTextFrame -and $shape.TextFrame.HasText) {
                    $text = [string]$shape.TextFrame.TextRange.Text
                    if (-not [string]::IsNullOrWhiteSpace($text)) {
                        # 改行を {/} に置換
                        $text = $text -replace "`r`n", "{/}"
                        $text = $text -replace "`n", "{/}"
                        $text = $text -replace "`r", "{/}"
                        
                        # vertical tab (\v) などがある場合
                        $text = $text -replace "\v", "{/}"
                        
                        $slideTexts.Add($text)
                    }
                }
            } catch {}
        }

        if ($slideTexts.Count -gt 0) {
            $joinedText = [string]::Join("{|}", $slideTexts)
            $results += [pscustomobject]@{
                Text = $joinedText
                Property = "Slide $i"
            }
        }

        # ノートテキストの収集
        try {
            if ($slide.HasNotesPage) {
                $notesPage = $slide.NotesPage
                $noteTexts = New-Object System.Collections.Generic.List[string]
                foreach ($shape in $notesPage.Shapes) {
                    try {
                        # Type 2 = Placeholder
                        # プレースホルダーの中からノート本体（Type 2 またはノートフレーム）を探す
                        if ($shape.HasTextFrame -and $shape.TextFrame.HasText) {
                            $text = [string]$shape.TextFrame.TextRange.Text
                            if (-not [string]::IsNullOrWhiteSpace($text)) {
                                # Slide number text placeholder 等の除外（簡易的に全テキストをまとめる）
                                $text = $text -replace "`r`n", "{/}"
                                $text = $text -replace "`n", "{/}"
                                $text = $text -replace "`r", "{/}"
                                $text = $text -replace "\v", "{/}"
                                $noteTexts.Add($text)
                            }
                        }
                    } catch {}
                }

                if ($noteTexts.Count -gt 0) {
                    # ノートの場合、日付やスライド番号のプレースホルダも拾う可能性があるが、
                    # まずは全てまとめる仕様とする
                    $joinedNoteText = [string]::Join("{|}", $noteTexts)
                    $results += [pscustomobject]@{
                        Text = $joinedNoteText
                        Property = "Slide $i Note"
                    }
                }
            }
        } catch {}
    }
} finally {
    if ($pr) { $pr.Close(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($pr) }
}

return , $results
