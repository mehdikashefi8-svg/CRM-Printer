param([Parameter(Mandatory=$true, Position=0)][string]$ManifestPath)
$ErrorActionPreference = "Stop"
$word = $null
$processed = 0
$failed = 0
try {
    if (-not (Test-Path -LiteralPath $ManifestPath)) { throw "فایل فهرست ورودی پیدا نشد: $ManifestPath" }
    $items = @(Import-Csv -LiteralPath $ManifestPath -Encoding UTF8)
    if ($items.Count -eq 0) { Write-Output "فایلی برای درج شماره وجود ندارد."; exit 0 }
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    foreach ($item in $items) {
        $path = [System.IO.Path]::GetFullPath($item.FilePath)
        $backup = "$path.before_page2_number.bak"
        $doc = $null
        try {
            if (-not (Test-Path -LiteralPath $path)) { throw "فایل خروجی پیدا نشد: $path" }
            Copy-Item -LiteralPath $path -Destination $backup -Force
            $doc = $word.Documents.Open($path, $false, $false, $false)
            $pagesBefore = $doc.ComputeStatistics(2)
            if ($pagesBefore -lt 2) { throw "سند کمتر از دو صفحه دارد؛ شماره درج نشد." }
            $anchorRange = $doc.GoTo(1, 1, 2)
            if ($null -eq $anchorRange) { throw "موقعیت صفحه دوم در Word پیدا نشد." }
            $pageSetup = $anchorRange.Sections.Item(1).PageSetup
            $width = 115.0; $height = 20.0
            $left = [double]$pageSetup.PageWidth - [double]$pageSetup.RightMargin - $width
            $top = [double]$pageSetup.PageHeight - [double]$pageSetup.BottomMargin - $height
            $shape = $doc.Shapes.AddTextbox(1, $left, $top, $width, $height, $anchorRange)
            $shape.RelativeHorizontalPosition = 1; $shape.RelativeVerticalPosition = 1
            $shape.Left = $left; $shape.Top = $top; $shape.LockAnchor = $true
            $shape.WrapFormat.Type = 3
            $shape.Line.Visible = 0; $shape.Fill.Visible = 0
            $frame = $shape.TextFrame
            $frame.MarginLeft = 0; $frame.MarginRight = 0
            $frame.MarginTop = 0; $frame.MarginBottom = 0; $frame.WordWrap = $false
            $textRange = $frame.TextRange
            $textRange.Text = [string]$item.CaseNumber
            $textRange.Font.Name = "B Zar"; $textRange.Font.Size = 12
            $textRange.ParagraphFormat.Alignment = 2
            try { $textRange.ParagraphFormat.ReadingOrder = 1 } catch {}
            $doc.Save()
            $pagesAfter = $doc.ComputeStatistics(2)
            if ($pagesAfter -ne $pagesBefore) { throw "تعداد صفحات پس از درج شماره تغییر کرد ($pagesBefore -> $pagesAfter)." }
            $doc.Close(0); $doc = $null
            Remove-Item -LiteralPath $backup -Force
            $processed++
            Write-Output "شماره $($item.CaseNumber) درج شد: $([System.IO.Path]::GetFileName($path))"
        } catch {
            $failed++
            if ($doc -ne $null) { try { $doc.Close(0) } catch {}; $doc = $null }
            if (Test-Path -LiteralPath $backup) {
                Copy-Item -LiteralPath $backup -Destination $path -Force
                Remove-Item -LiteralPath $backup -Force
            }
            Write-Error "خطا در فایل $path : $($_.Exception.Message)"
        }
    }
    Write-Output "گزارش درج شماره: موفق=$processed ، ناموفق=$failed"
    if ($failed -gt 0) { exit 2 }
} finally {
    if ($word -ne $null) {
        try { $word.Quit() } catch {}
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word)
    }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
