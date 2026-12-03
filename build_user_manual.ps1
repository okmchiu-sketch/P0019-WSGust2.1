$ErrorActionPreference = 'Stop'

$workspace = 'C:\Python\P0019-WSGust'
$assetDir = Join-Path $workspace 'manual_assets'
$outputDocx = Join-Path $workspace 'P0019-WSGust_使用者操作手冊.docx'
$qaPdf = Join-Path $assetDir 'P0019-WSGust_使用者操作手冊_QA.pdf'
$bananaPath = Join-Path $workspace 'banana_gui.png'

if (-not (Test-Path -LiteralPath $assetDir)) {
    New-Item -ItemType Directory -Path $assetDir | Out-Null
}

Add-Type -AssemblyName System.Drawing

function Get-Color([string]$hex) {
    return [System.Drawing.ColorTranslator]::FromHtml($hex)
}

function Add-Text($graphics, $text, $font, $brush, $x, $y) {
    $graphics.DrawString($text, $font, $brush, [single]$x, [single]$y)
}

function New-ScreenMockup([string]$kind, [string]$path) {
    $bitmap = New-Object System.Drawing.Bitmap 1400, 780
    $bitmap.SetResolution(144, 144)
    $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
    $graphics.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $graphics.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::ClearTypeGridFit
    $graphics.Clear((Get-Color '#F3F6FA'))

    $navyBrush = New-Object System.Drawing.SolidBrush (Get-Color '#17365D')
    $blueBrush = New-Object System.Drawing.SolidBrush (Get-Color '#2E74B5')
    $inkBrush = New-Object System.Drawing.SolidBrush (Get-Color '#1F2937')
    $mutedBrush = New-Object System.Drawing.SolidBrush (Get-Color '#5F6B7A')
    $whiteBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::White)
    $yellowBrush = New-Object System.Drawing.SolidBrush (Get-Color '#FFF4CE')
    $redBrush = New-Object System.Drawing.SolidBrush (Get-Color '#FDE7E9')
    $greenBrush = New-Object System.Drawing.SolidBrush (Get-Color '#DFF3E4')
    $borderPen = New-Object System.Drawing.Pen (Get-Color '#C7D2E0'), 2
    $bluePen = New-Object System.Drawing.Pen (Get-Color '#2E74B5'), 3
    $fontTitle = New-Object System.Drawing.Font 'Microsoft JhengHei UI', 22, ([System.Drawing.FontStyle]::Bold)
    $fontSub = New-Object System.Drawing.Font 'Microsoft JhengHei UI', 21, ([System.Drawing.FontStyle]::Bold)
    $fontBody = New-Object System.Drawing.Font 'Microsoft JhengHei UI', 18
    $fontSmall = New-Object System.Drawing.Font 'Microsoft JhengHei UI', 15
    $fontAlert = New-Object System.Drawing.Font 'Microsoft JhengHei UI', 23, ([System.Drawing.FontStyle]::Bold)

    $graphics.FillRectangle($navyBrush, 40, 34, 1320, 66)
    $windowTitle = switch ($kind) {
        'main' { '富邦產險－香蕉參數保險－P0019 最大風速資料處理' }
        'missing' { 'CODIS 資料缺漏' }
        'manual' { '手動調整風速資料檔－重要提醒' }
        'progress' { '保單資料處理進度' }
    }
    Add-Text $graphics $windowTitle $fontTitle $whiteBrush 74 49

    switch ($kind) {
        'main' {
            if (Test-Path -LiteralPath $bananaPath) {
                $banana = [System.Drawing.Image]::FromFile($bananaPath)
                try { $graphics.DrawImage($banana, 90, 135, 150, 150) } finally { $banana.Dispose() }
            }
            Add-Text $graphics '請輸入資料處理的日期時間範圍' $fontSub $inkBrush 315 145
            Add-Text $graphics '請使用下拉選單選擇年、月、日、時' $fontBody $mutedBrush 315 198
            Add-Text $graphics '開始時間' $fontBody $inkBrush 230 326
            Add-Text $graphics '結束時間' $fontBody $inkBrush 230 406
            $labels = @('年','月','日','時')
            $values1 = @('2026','07','10','01')
            $values2 = @('2026','07','11','24')
            for ($i=0; $i -lt 4; $i++) {
                $x = 410 + ($i * 175)
                Add-Text $graphics $labels[$i] $fontSmall $mutedBrush ($x + 43) 285
                $graphics.FillRectangle($whiteBrush, $x, 320, 130, 52)
                $graphics.DrawRectangle($borderPen, $x, 320, 130, 52)
                Add-Text $graphics $values1[$i] $fontBody $inkBrush ($x + 20) 328
                $graphics.FillRectangle($whiteBrush, $x, 400, 130, 52)
                $graphics.DrawRectangle($borderPen, $x, 400, 130, 52)
                Add-Text $graphics $values2[$i] $fontBody $inkBrush ($x + 20) 408
            }
            Add-Text $graphics '是否手動調整風速資料檔：' $fontBody $inkBrush 230 510
            Add-Text $graphics '◉ 否' $fontBody $inkBrush 660 510
            Add-Text $graphics '○ 是（開啟 merged_WSGust.xlsx）' $fontBody $inkBrush 800 510
            $graphics.FillRectangle($blueBrush, 480, 610, 190, 58)
            Add-Text $graphics '開始執行' $fontSub $whiteBrush 520 621
            $graphics.FillRectangle($whiteBrush, 720, 610, 150, 58)
            $graphics.DrawRectangle($borderPen, 720, 610, 150, 58)
            Add-Text $graphics '取消' $fontSub $inkBrush 764 621
        }
        'missing' {
            $graphics.FillEllipse($yellowBrush, 90, 155, 100, 100)
            Add-Text $graphics '!' $fontAlert $inkBrush 132 180
            Add-Text $graphics '檢查到 2 筆 CODIS 資料缺漏：' $fontSub $inkBrush 235 150
            Add-Text $graphics 'C0K480｜2026-07-10｜找不到檔案：C0K480-2026-07-10.csv' $fontBody $inkBrush 235 218
            Add-Text $graphics 'C0K480｜2026-07-11｜找不到檔案：C0K480-2026-07-11.csv' $fontBody $inkBrush 235 265
            Add-Text $graphics '完整紀錄：LOG\CODIS缺漏觀測站_YYYYMMDD_HHMMSS.log' $fontSmall $mutedBrush 235 335
            Add-Text $graphics '是否仍要繼續執行？' $fontSub $inkBrush 235 410
            $graphics.FillRectangle($blueBrush, 760, 575, 150, 58)
            Add-Text $graphics '是' $fontSub $whiteBrush 818 586
            $graphics.FillRectangle($whiteBrush, 950, 575, 150, 58)
            $graphics.DrawRectangle($borderPen, 950, 575, 150, 58)
            Add-Text $graphics '否' $fontSub $inkBrush 1008 586
        }
        'manual' {
            $graphics.FillRectangle($redBrush, 80, 135, 1240, 125)
            Add-Text $graphics '！！！請勿手動關閉 EXCEL！！！' $fontAlert $inkBrush 390 174
            Add-Text $graphics '已開啟風速資料檔：' $fontBody $inkBrush 120 315
            Add-Text $graphics 'OUTPUT\merged_WSGust.xlsx' $fontSub $blueBrush 490 310
            Add-Text $graphics '完成調整後，請保持 EXCEL 開啟，回到此視窗按「確定」。' $fontBody $inkBrush 120 400
            Add-Text $graphics '程式會自動儲存並關閉所有 Excel 活頁簿，再繼續處理。' $fontBody $inkBrush 120 458
            Add-Text $graphics '按「取消」將中止後續處理。' $fontSmall $mutedBrush 120 520
            $graphics.FillRectangle($blueBrush, 760, 620, 170, 58)
            Add-Text $graphics '確定' $fontSub $whiteBrush 815 631
            $graphics.FillRectangle($whiteBrush, 970, 620, 170, 58)
            $graphics.DrawRectangle($borderPen, 970, 620, 170, 58)
            Add-Text $graphics '取消' $fontSub $inkBrush 1025 631
        }
        'progress' {
            if (Test-Path -LiteralPath $bananaPath) {
                $banana = [System.Drawing.Image]::FromFile($bananaPath)
                try { $graphics.DrawImage($banana, 120, 205, 180, 180) } finally { $banana.Dispose() }
            }
            Add-Text $graphics '處理共 100 筆，目前處理第 42 筆資料' $fontSub $inkBrush 365 210
            Add-Text $graphics '完成度：42.0%' $fontBody $mutedBrush 365 285
            $graphics.FillRectangle($whiteBrush, 365, 355, 760, 48)
            $graphics.DrawRectangle($borderPen, 365, 355, 760, 48)
            $graphics.FillRectangle($blueBrush, 368, 358, 317, 42)
            $graphics.FillRectangle($greenBrush, 365, 465, 760, 85)
            Add-Text $graphics '請等待程式完成，進度視窗會自動關閉。' $fontBody $inkBrush 465 490
        }
    }

    $bitmap.Save($path, [System.Drawing.Imaging.ImageFormat]::Png)
    $graphics.Dispose()
    $bitmap.Dispose()
    foreach ($item in @($navyBrush,$blueBrush,$inkBrush,$mutedBrush,$whiteBrush,$yellowBrush,$redBrush,$greenBrush,$borderPen,$bluePen,$fontTitle,$fontSub,$fontBody,$fontSmall,$fontAlert)) {
        $item.Dispose()
    }
}

$mainPng = Join-Path $assetDir 'screen_01_main.png'
$missingPng = Join-Path $assetDir 'screen_02_missing.png'
$manualPng = Join-Path $assetDir 'screen_03_manual.png'
$progressPng = Join-Path $assetDir 'screen_04_progress.png'
New-ScreenMockup 'main' $mainPng
New-ScreenMockup 'missing' $missingPng
New-ScreenMockup 'manual' $manualPng
New-ScreenMockup 'progress' $progressPng

function Convert-HexToWordColor([string]$hex) {
    $clean = $hex.TrimStart('#')
    $r = [Convert]::ToInt32($clean.Substring(0,2),16)
    $g = [Convert]::ToInt32($clean.Substring(2,2),16)
    $b = [Convert]::ToInt32($clean.Substring(4,2),16)
    return $r + (256 * $g) + (65536 * $b)
}

$wdColorNavy = Convert-HexToWordColor '#17365D'
$wdColorBlue = Convert-HexToWordColor '#2E74B5'
$wdColorDarkBlue = Convert-HexToWordColor '#1F4D78'
$wdColorMuted = Convert-HexToWordColor '#5F6B7A'
$wdColorLightBlue = Convert-HexToWordColor '#E8EEF5'
$wdColorLightGray = Convert-HexToWordColor '#F2F4F7'
$wdColorPaleYellow = Convert-HexToWordColor '#FFF4CE'
$wdColorPaleRed = Convert-HexToWordColor '#FDE7E9'
$wdColorWhite = Convert-HexToWordColor '#FFFFFF'

$word = $null
$doc = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Add()
    $sel = $word.Selection
    $script:doc = $doc
    $script:sel = $sel
    $script:wdColorNavy = $wdColorNavy
    $script:wdColorMuted = $wdColorMuted
    $script:wdColorLightBlue = $wdColorLightBlue
    $script:wdColorLightGray = $wdColorLightGray

    $section = $doc.Sections.Item(1)
    $section.PageSetup.PaperSize = 2
    $section.PageSetup.TopMargin = 72
    $section.PageSetup.BottomMargin = 72
    $section.PageSetup.LeftMargin = 72
    $section.PageSetup.RightMargin = 72
    $section.PageSetup.HeaderDistance = 35.4
    $section.PageSetup.FooterDistance = 35.4

    $normal = $doc.Styles.Item(-1)
    $normal.Font.Name = 'Microsoft JhengHei'
    $normal.Font.NameFarEast = 'Microsoft JhengHei'
    $normal.Font.Size = 10.5
    $normal.Font.Color = Convert-HexToWordColor '#1F2937'
    $normal.ParagraphFormat.SpaceAfter = 6
    $normal.ParagraphFormat.LineSpacingRule = 5
    $normal.ParagraphFormat.LineSpacing = 15

    $h1 = $doc.Styles.Item(-2)
    $h1.Font.Name = 'Microsoft JhengHei'
    $h1.Font.NameFarEast = 'Microsoft JhengHei'
    $h1.Font.Size = 16
    $h1.Font.Bold = -1
    $h1.Font.Color = $wdColorBlue
    $h1.ParagraphFormat.SpaceBefore = 18
    $h1.ParagraphFormat.SpaceAfter = 10
    $h1.ParagraphFormat.KeepWithNext = -1

    $h2 = $doc.Styles.Item(-3)
    $h2.Font.Name = 'Microsoft JhengHei'
    $h2.Font.NameFarEast = 'Microsoft JhengHei'
    $h2.Font.Size = 13
    $h2.Font.Bold = -1
    $h2.Font.Color = $wdColorBlue
    $h2.ParagraphFormat.SpaceBefore = 14
    $h2.ParagraphFormat.SpaceAfter = 7
    $h2.ParagraphFormat.KeepWithNext = -1

    $h3 = $doc.Styles.Item(-4)
    $h3.Font.Name = 'Microsoft JhengHei'
    $h3.Font.NameFarEast = 'Microsoft JhengHei'
    $h3.Font.Size = 12
    $h3.Font.Bold = -1
    $h3.Font.Color = $wdColorDarkBlue
    $h3.ParagraphFormat.SpaceBefore = 10
    $h3.ParagraphFormat.SpaceAfter = 5
    $h3.ParagraphFormat.KeepWithNext = -1

    $header = $section.Headers.Item(1).Range
    $header.Text = 'P0019-WSGust 使用者操作手冊'
    $header.Font.NameFarEast = 'Microsoft JhengHei'
    $header.Font.Size = 8.5
    $header.Font.Color = $wdColorMuted
    $header.ParagraphFormat.Alignment = 0

    $footer = $section.Footers.Item(1).Range
    $footer.Text = '富邦產險－香蕉參數保險　｜　第 '
    $footer.Collapse(0)
    $section.Footers.Item(1).Range.Fields.Add($footer, 33) | Out-Null
    $footer = $section.Footers.Item(1).Range
    $footer.Collapse(0)
    $footer.InsertAfter(' 頁／共 ')
    $footer.Collapse(0)
    $section.Footers.Item(1).Range.Fields.Add($footer, 26) | Out-Null
    $footer = $section.Footers.Item(1).Range
    $footer.Collapse(0)
    $footer.InsertAfter(' 頁')
    $section.Footers.Item(1).Range.Font.NameFarEast = 'Microsoft JhengHei'
    $section.Footers.Item(1).Range.Font.Size = 8.5
    $section.Footers.Item(1).Range.Font.Color = $wdColorMuted
    $section.Footers.Item(1).Range.ParagraphFormat.Alignment = 2

    function Add-Paragraph([string]$text, [int]$styleId = -1, [bool]$bold = $false, [int]$align = 0, [double]$spaceAfter = 6) {
        $script:sel.Style = $script:doc.Styles.Item($styleId)
        $script:sel.ParagraphFormat.Alignment = $align
        $script:sel.ParagraphFormat.SpaceAfter = $spaceAfter
        $script:sel.Font.Bold = if ($bold) { -1 } else { 0 }
        $script:sel.TypeText($text)
        $script:sel.TypeParagraph()
        $script:sel.Style = $script:doc.Styles.Item(-1)
        $script:sel.Font.Bold = 0
    }

    function Add-Bullet([string]$text) {
        $script:sel.Style = $script:doc.Styles.Item(-1)
        $script:sel.TypeText($text)
        $p = $script:sel.Paragraphs.Item(1).Range
        $p.ListFormat.ApplyBulletDefault()
        $p.ParagraphFormat.LeftIndent = 27
        $p.ParagraphFormat.FirstLineIndent = -13.5
        $p.ParagraphFormat.SpaceAfter = 4
        $script:sel.TypeParagraph()
        $script:sel.Range.ListFormat.RemoveNumbers()
    }

    function Add-Numbered([string]$text) {
        $script:sel.Style = $script:doc.Styles.Item(-1)
        $script:sel.TypeText($text)
        $p = $script:sel.Paragraphs.Item(1).Range
        $p.ListFormat.ApplyNumberDefault()
        $p.ParagraphFormat.LeftIndent = 27
        $p.ParagraphFormat.FirstLineIndent = -13.5
        $p.ParagraphFormat.SpaceAfter = 4
        $script:sel.TypeParagraph()
    }

    function Add-Callout([string]$label, [string]$text, [int]$fillColor = $wdColorPaleYellow) {
        $script:sel.Style = $script:doc.Styles.Item(-1)
        $start = $script:sel.Start
        $script:sel.Font.Bold = -1
        $script:sel.TypeText($label + '　')
        $script:sel.Font.Bold = 0
        $script:sel.TypeText($text)
        $script:sel.TypeParagraph()
        $range = $script:doc.Range($start, $script:sel.Start - 1)
        $range.Shading.BackgroundPatternColor = $fillColor
        $range.ParagraphFormat.LeftIndent = 8
        $range.ParagraphFormat.RightIndent = 8
        $range.ParagraphFormat.SpaceBefore = 6
        $range.ParagraphFormat.SpaceAfter = 8
    }

    function Add-Table($headers, $rows, $widths) {
        $table = $script:doc.Tables.Add($script:sel.Range, $rows.Count + 1, $headers.Count)
        $table.AllowAutoFit = $false
        $table.Borders.Enable = 1
        $table.Rows.Item(1).HeadingFormat = -1
        $table.Rows.Item(1).Shading.BackgroundPatternColor = $script:wdColorLightBlue
        for ($c=1; $c -le $headers.Count; $c++) {
            $table.Cell(1,$c).Range.Text = [string]$headers[$c-1]
            $table.Cell(1,$c).Range.Font.Bold = -1
            $table.Cell(1,$c).Range.Font.Color = $script:wdColorNavy
            $table.Columns.Item($c).Width = [double]$widths[$c-1]
        }
        for ($r=1; $r -le $rows.Count; $r++) {
            for ($c=1; $c -le $headers.Count; $c++) {
                $table.Cell($r+1,$c).Range.Text = [string]$rows[$r-1][$c-1]
            }
        }
        $table.Range.Font.Name = 'Microsoft JhengHei'
        $table.Range.Font.NameFarEast = 'Microsoft JhengHei'
        $table.Range.Font.Size = 9
        $table.Range.ParagraphFormat.SpaceAfter = 2
        $table.Range.Cells.VerticalAlignment = 1
        $script:sel.SetRange($table.Range.End, $table.Range.End)
        $script:sel.TypeParagraph()
    }

    function Add-CodeBlock([string[]]$lines) {
        $start = $script:sel.Start
        foreach ($line in $lines) {
            $script:sel.TypeText($line)
            $script:sel.TypeParagraph()
        }
        $range = $script:doc.Range($start, $script:sel.Start - 1)
        $range.Font.Name = 'Consolas'
        $range.Font.NameFarEast = 'Microsoft JhengHei'
        $range.Font.Size = 9
        $range.Shading.BackgroundPatternColor = $script:wdColorLightGray
        $range.ParagraphFormat.LeftIndent = 12
        $range.ParagraphFormat.RightIndent = 12
        $range.ParagraphFormat.SpaceBefore = 3
        $range.ParagraphFormat.SpaceAfter = 3
    }

    function Add-Figure([string]$path, [string]$caption) {
        $shape = $script:sel.InlineShapes.AddPicture($path, $false, $true)
        $shape.LockAspectRatio = -1
        $shape.Width = 450
        $script:sel.SetRange($shape.Range.End, $shape.Range.End)
        $script:sel.TypeParagraph()
        $script:sel.ParagraphFormat.Alignment = 1
        $script:sel.Font.NameFarEast = 'Microsoft JhengHei'
        $script:sel.Font.Size = 9
        $script:sel.Font.Italic = -1
        $script:sel.Font.Color = $script:wdColorMuted
        $script:sel.TypeText($caption)
        $script:sel.TypeParagraph()
        $script:sel.Font.Italic = 0
        $script:sel.ParagraphFormat.Alignment = 0
    }

    # 封面：editorial_cover
    $sel.TypeParagraph(); $sel.TypeParagraph(); $sel.TypeParagraph(); $sel.TypeParagraph()
    if (Test-Path -LiteralPath $bananaPath) {
        $coverImage = $sel.InlineShapes.AddPicture($bananaPath, $false, $true)
        $coverImage.LockAspectRatio = -1
        $coverImage.Width = 95
        $sel.SetRange($coverImage.Range.End, $coverImage.Range.End)
        $sel.TypeParagraph()
    }
    $sel.ParagraphFormat.Alignment = 1
    $sel.Font.NameFarEast = 'Microsoft JhengHei'
    $sel.Font.Size = 11
    $sel.Font.Bold = -1
    $sel.Font.Color = $wdColorBlue
    $sel.TypeText('系統操作指南')
    $sel.TypeParagraph()
    $sel.Font.Size = 27
    $sel.Font.Color = $wdColorNavy
    $sel.TypeText('P0019-WSGust')
    $sel.TypeParagraph()
    $sel.Font.Size = 18
    $sel.Font.Bold = 0
    $sel.Font.Color = $wdColorDarkBlue
    $sel.TypeText('香蕉參數保險最大風速資料處理系統')
    $sel.TypeParagraph(); $sel.TypeParagraph()
    $sel.Font.Size = 12
    $sel.Font.Color = $wdColorMuted
    $sel.TypeText('使用者操作手冊')
    $sel.TypeParagraph(); $sel.TypeParagraph(); $sel.TypeParagraph()
    $sel.Font.Size = 10
    $sel.TypeText('版本日期：2026 年 9 月 7 日')
    $sel.TypeParagraph()
    $sel.TypeText('適用程式：P0019-WSGust.exe')
    $sel.InsertBreak(7)

    Add-Paragraph '文件導覽' -2
    $tocRange = $sel.Range
    $toc = $doc.TablesOfContents.Add($tocRange, $true, 1, 3)
    $sel.SetRange($toc.Range.End, $toc.Range.End)
    $sel.InsertBreak(7)

    Add-Paragraph '1. 系統用途與處理流程' -2
    Add-Paragraph '本系統將保單指定觀測站的 CODIS CSV 風速資料彙整為 Excel，依保單的主測站與備用測站順序取得最大瞬間風，計算風力級數、賠付比例與預估理賠金額，最後回寫保單觀測站 Excel。'
    Add-Callout '快速理解' '操作前準備保單 Excel 與 CODIS CSV；啟動程式後選擇期間，確認缺漏資料，必要時手動調整合併檔，等待進度完成，再檢查自動開啟的保單 Excel。' $wdColorLightBlue
    Add-Paragraph '1.1 完整處理順序' -3
    foreach ($step in @(
        '讀取 config-codis.ini，確認 CODIS、輸出目錄、保單檔及合併檔位置。',
        '讀取保單中的主測站及備用測站代號，檢查所選日期是否缺少 CODIS CSV。',
        '依日期、觀測站與檔名規則篩選 CSV，產生 OUTPUT\merged_WSGust.xlsx。',
        '若選擇手動調整，開啟合併檔供使用者修正，再由程式自動儲存及關閉 Excel。',
        '逐筆處理保單並顯示總筆數、目前筆數、百分比與進度條。',
        '回寫保單 Excel 的 I 至 O 欄，開啟結果檔並顯示 5 秒完成訊息。'
    )) { Add-Numbered $step }

    Add-Paragraph '1.2 建議資料夾配置' -3
    Add-CodeBlock @(
        'P0019-WSGust\',
        '├─ P0019-WSGust.exe',
        '├─ config-codis.ini',
        '├─ 香蕉參數險_保單觀測站資訊.xlsx',
        '├─ banana_gui.png',
        '├─ CODIS\            （原始觀測站 CSV）',
        '├─ OUTPUT\           （merged_WSGust.xlsx）',
        '└─ LOG\              （執行與缺漏紀錄）'
    )

    Add-Paragraph '2. 執行前準備' -2
    Add-Paragraph '2.1 系統與檔案需求' -3
    foreach ($item in @(
        'Windows 電腦；執行檔為單一 EXE，不需另外安裝 Python。',
        'Microsoft Excel：若使用「手動調整」及結果自動開啟功能，電腦需可正常開啟 .xlsx。',
        'config-codis.ini 必須可被程式讀取；建議與 EXE 放在同一資料夾。',
        '保單觀測站 Excel 必須存在，且欄名符合本手冊第 4 節。',
        'CODIS CSV 檔名、日期與測站代號必須符合第 5 節。'
    )) { Add-Bullet $item }
    Add-Callout '重要' '執行前請先關閉 OUTPUT\merged_WSGust.xlsx 與保單觀測站 Excel，以免程式無法刪除舊檔或回寫結果。' $wdColorPaleRed

    Add-Paragraph '3. 設定檔 config.ins／config-codis.ini 參數說明' -2
    Add-Callout '檔名確認' '使用者需求中稱為 config.ins；目前程式實際固定讀取的檔名是 config-codis.ini。請勿命名為 config.ins、config.ini 或 config-codis.ini.txt，否則程式可能找不到設定。' $wdColorPaleYellow
    Add-Paragraph '3.1 現行設定範例' -3
    Add-CodeBlock @(
        '[DEFAULT]',
        'codis_directory = CODIS',
        'output_directory = OUTPUT',
        'policy_file = 香蕉參數險_保單觀測站資訊.xlsx',
        'wind_data_file = merged_WSGust.xlsx'
    )
    Add-Paragraph '3.2 參數逐項說明' -3
    Add-Table @('參數','必要性','用途','範例與注意事項') @(
        @('codis_directory','必要','CODIS 原始 CSV 所在目錄。','CODIS；相對路徑以設定檔所在資料夾為基準，也可填絕對路徑。'),
        @('output_directory','必要','存放合併後風速 Excel。','OUTPUT；不存在時程式會自動建立。'),
        @('policy_file','必要','保單觀測站資料及計算結果回寫檔。','香蕉參數險_保單觀測站資訊.xlsx；執行時不可被其他 Excel 程序鎖定。'),
        @('wind_data_file','必要','合併後風速資料檔名或完整路徑。','merged_WSGust.xlsx；相對檔名會放在 output_directory。')
    ) @(105,58,145,160)
    Add-Paragraph '3.3 相對路徑與絕對路徑' -3
    Add-Bullet '相對路徑：例如 CODIS、OUTPUT，會從 config-codis.ini 所在資料夾開始尋找。'
    Add-Bullet '絕對路徑：例如 D:\P0019_Data\CODIS，可將資料放在其他磁碟。'
    Add-Bullet '路徑含中文或空白可直接填寫，不需加引號。設定檔請以 UTF-8 儲存。'

    Add-Paragraph '4. 保單觀測站 Excel 格式' -2
    Add-Paragraph '程式以第一列欄名辨識資料。下列五個欄位為必要欄位，欄名必須完全一致。測站名稱欄可以保留，但不參與程式比對。'
    Add-Table @('必要欄位','內容','範例','規則') @(
        @('保單號碼','保單唯一識別碼','0426EBW0000001','空白會使 Log 名稱以 NA 替代。'),
        @('主測站代號','第一順位測站','C0F0B0','每個時間點先取主測站有效值。'),
        @('備用測站1代號','第二順位測站','K2F750','主站為空白或 X 時才依序取用。'),
        @('備用測站2代號','第三順位測站','C0F850','可空白；前兩站無有效值時取用。'),
        @('保額','預估理賠計算基礎','73925','可含逗號；無法轉為數字時預估理賠金額為 0。')
    ) @(95,145,100,130)
    Add-Callout '比對規則' '每一時間點依「主測站 → 備用測站 1 → 備用測站 2」順序，取第一個不是空白、不是 X 的 WSGust 值；再從整段期間找最大值。' $wdColorLightBlue

    Add-Paragraph '5. CODIS CSV 格式與命名' -2
    Add-Paragraph '5.1 檔名規則' -3
    Add-CodeBlock @('觀測站代號-YYYY-MM-DD.csv','例如：C0F0B0-2026-07-11.csv')
    Add-Bullet '檔名必須包含有效日期 YYYY-MM-DD，日期前方文字會視為觀測站代號。'
    Add-Bullet '程式只處理保單 Excel 中出現的觀測站代號。'
    Add-Bullet '檔名含「複製」或 (1) 至 (9) 的備份檔會自動略過。'
    Add-Bullet '支援 UTF-8；讀取失敗時會再嘗試 Big5。'
    Add-Paragraph '5.2 CSV 欄位規則' -3
    Add-Table @('項目','規則','可接受範例') @(
        @('時間欄','第一欄，內容需可轉為 0 至 24 的小時。','0、01、12、24'),
        @('風速欄','欄名包含 WSGust 或「最大瞬間風」。','WSGust、最大瞬間風(m/s)'),
        @('風速值','數值可參與最大值計算；X 或空白視為無效。','8.5、20.6、X、空白'),
        @('24 時','YYYY-MM-DD 的 24 時等同隔日 00 時，但仍使用來源檔日期命名。','2026-07-11-24')
    ) @(100,230,135)

    Add-Paragraph '6. 畫面操作與完整步驟' -2
    Add-Paragraph '6.1 啟動畫面：選擇日期時間與手動調整' -3
    Add-Figure $mainPng '圖 1　啟動畫面示意（依現行程式欄位重製）'
    Add-Table @('畫面項目','操作方式') @(
        @('開始時間','依序選擇年、月、日、時；小時可選 01 至 24。'),
        @('結束時間','必須等於或晚於開始時間。'),
        @('手動調整－否','直接使用程式產生的 merged_WSGust.xlsx 進行保單計算。'),
        @('手動調整－是','合併後自動開啟 merged_WSGust.xlsx，等待使用者修正。'),
        @('開始執行','開始檢查 CODIS 完整性及後續處理。'),
        @('取消／Esc','不執行並結束程式。')
    ) @(145,323)
    Add-Callout '日期提醒' '畫面上的 24 時代表該來源日期結束時刻，例如 2026-07-11-24 等同 2026-07-12-00。' $wdColorPaleYellow

    Add-Paragraph '6.2 CODIS 缺漏提示' -3
    Add-Figure $missingPng '圖 2　CODIS 資料缺漏提示示意'
    Add-Bullet '「是」：忽略缺漏並繼續；缺漏測站會記錄於 LOG，相關保單 O 欄會標示「測站代號-無CODIS資料」。'
    Add-Bullet '「否」：立即停止，不執行合併與保單回寫。'
    Add-Bullet '畫面最多預覽 15 筆；其餘缺漏請開啟訊息中所列 LOG 檔查看。'

    Add-Paragraph '6.3 手動調整 merged_WSGust.xlsx' -3
    Add-Figure $manualPng '圖 3　手動調整提醒示意'
    Add-Numbered '在 Excel 中檢查或修正各觀測站風速。A 欄為時間，B 欄起為測站代號。'
    Add-Numbered '完成後不要關閉 Excel，也不要另存為其他檔名。'
    Add-Numbered '回到提醒視窗按「確定」，由程式自動儲存並關閉 Excel，再繼續保單計算。'
    Add-Numbered '若不繼續，按「取消」中止後續處理。'
    Add-Callout '高風險提醒' '程式按「確定」後會儲存並關閉目前 Excel 應用程式中的所有活頁簿。操作前請先自行保存其他工作；若有尚未命名的活頁簿，程式會為避免資料遺失而取消自動關閉並顯示錯誤。' $wdColorPaleRed

    Add-Paragraph '6.4 保單處理進度' -3
    Add-Figure $progressPng '圖 4　保單處理進度示意'
    Add-Bullet '「處理共 X 筆」為保單 Excel 的資料列數。'
    Add-Bullet '「目前處理第 Y 筆」會在每張保單開始計算時更新。'
    Add-Bullet '完成度以百分比顯示至小數 1 位，並與進度條同步。'
    Add-Bullet '視窗會在處理完成或發生錯誤時自動關閉，使用者不需手動關閉。'

    Add-Paragraph '6.5 執行完成' -3
    Add-Bullet '程式自動開啟保單觀測站 Excel。'
    Add-Bullet '完成訊息列出本次日期時間範圍與結果檔位置，5 秒後自動關閉。'
    Add-Bullet '請檢查 I 至 O 欄，並依公司作業規範保存或另存結果。'

    Add-Paragraph '7. 輸出檔案說明' -2
    Add-Paragraph '7.1 合併風速檔 merged_WSGust.xlsx' -3
    Add-Table @('欄位','內容') @(
        @('A 欄：時間','格式 YYYY-MM-DD-HH，依時間由新到舊排列。'),
        @('B 欄起：觀測站','每一欄為一個測站代號，儲存該時間的 WSGust。'),
        @('空白或 X','保單計算時視為無效值，會依序改取備用測站。')
    ) @(150,318)
    Add-Paragraph '7.2 保單 Excel 回寫欄位' -3
    Add-Callout '覆寫範圍' '每次執行會先清空第 2 列以下 I 至 O 欄的舊資料，再寫入本次結果；其他欄位不在此清除範圍。' $wdColorPaleYellow
    Add-Table @('欄位','欄名','內容與格式') @(
        @('I','日期時間','本保單最大風速發生時間，例如 2026-07-11-08。'),
        @('J','最大風速','觀測站代號-最大風速，例如 C0F0B0-20.6。'),
        @('K','級數','依最大風速區間換算；無有效風速時寫入 0。'),
        @('L','賠付比例','百分比數值，例如 2、5、10、20、25、40、50。'),
        @('M','預估理賠金額','保額 × 賠付比例 ÷ 100；保額無效時為 0。'),
        @('N','處理日期時間','本次程式回寫時間，格式 YYYY-MM-DD HH:MM:SS。'),
        @('O','備註','缺少 CODIS 時寫入「測站代號-無CODIS資料」；多站以「、」分隔。')
    ) @(42,92,334)

    Add-Paragraph '8. 風速級數與賠付比例' -2
    Add-Paragraph '本系統依下列固定區間換算。邊界值依表列包含下限與上限；第 18 級為大於 61.3 m/s。'
    Add-Table @('級數','最大風速範圍（m/s）','賠付比例') @(
        @('7','13.9–17.1','2%'), @('8','17.2–20.7','5%'), @('9','20.8–24.4','10%'),
        @('10','24.5–28.4','20%'), @('11','28.5–32.6','25%'), @('12','32.7–36.9','40%'),
        @('13','37.0–41.4','50%'), @('14','41.5–46.1','50%'), @('15','46.2–50.9','50%'),
        @('16','51.0–56.0','50%'), @('17','56.1–61.2','50%'), @('18','大於 61.3','50%')
    ) @(80,230,158)
    Add-Callout '未達門檻' '最大風速低於 13.9 m/s、無有效資料或無法解析為數值時，賠付比例為 0。' $wdColorLightBlue

    Add-Paragraph '9. LOG 與稽核資料' -2
    Add-Table @('檔案','產生時機','內容') @(
        @('P0019-WSGust_YYYYMMDD_HHMMSS.log','每次執行','設定路徑、篩選檔案、讀取結果、錯誤與完成摘要。'),
        @('CODIS缺漏觀測站_YYYYMMDD_HHMMSS.log','發現 CODIS 缺漏','測站代號、日期、缺漏檔名及檢查範圍。'),
        @('保單號碼-WSGust-YYYY-MM-DD-HH-MM.txt','逐筆保單計算','逐時使用測站、WSGust、最大值、級數、賠付比例與預估理賠。')
    ) @(150,130,188)
    Add-Bullet '發生錯誤時，先查看時間最新的主 Log，再依保單號碼查看個別 TXT。'
    Add-Bullet 'LOG 建議依公司資料保存政策定期備份或清理。'

    Add-Paragraph '10. 常見錯誤與處理方式' -2
    Add-Table @('畫面／錯誤訊息','原因','建議處理') @(
        @('找不到 config-codis.ini','檔名、位置或副檔名不正確。','確認與 EXE 同層；顯示副檔名後避免成為 .ini.txt。'),
        @('找不到 policy_file','設定路徑錯誤或保單檔不存在。','核對 policy_file；相對路徑以設定檔位置為基準。'),
        @('policy_file 缺少欄位','必要欄名被改名、刪除或多出空白。','依第 4 節恢復五個必要欄名。'),
        @('查詢日期範圍內沒有符合條件的 CSV','期間、檔名或測站代號不符合。','核對日期、檔名及保單測站代號；檢查檔案是否被「複製」或 (1) 規則排除。'),
        @('無法找到 WSGust 列','CSV 沒有 WSGust／最大瞬間風欄。','修正欄名後重新執行。'),
        @('無法移除舊的風速合併檔案','merged_WSGust.xlsx 正被 Excel 開啟。','關閉該檔及 Excel 後重試。'),
        @('無法儲存保單觀測站檔案','保單 Excel 被鎖定或沒有寫入權限。','關閉保單 Excel，確認資料夾權限後重試。'),
        @('發現尚未命名的 Excel 活頁簿','手動調整時有未儲存的新活頁簿。','先另存或關閉該活頁簿，再重新操作。'),
        @('Failed to remove temporary directory: _MEI…','單檔 EXE 結束時 Windows、Excel 或防毒程式短暫占用解壓目錄。','通常不影響結果；先關閉 Excel。新版已隔離外部 Excel 的暫存 DLL 路徑。若持續發生，重新開機並請資訊人員檢查防毒排除政策。')
    ) @(155,135,178)

    Add-Paragraph '11. 每次執行檢核表' -2
    Add-Paragraph '執行前' -3
    foreach ($item in @(
        '確認 config-codis.ini 的四個參數。',
        '確認保單 Excel 必要欄位與保額。',
        '確認 CODIS CSV 檔名、日期、測站代號及 WSGust 欄。',
        '關閉舊的 merged_WSGust.xlsx 與保單結果檔。',
        '若可能使用手動調整，先保存其他 Excel 工作。'
    )) { Add-Bullet ('□ ' + $item) }
    Add-Paragraph '執行後' -3
    foreach ($item in @(
        '確認完成訊息的日期時間範圍。',
        '抽查 J 欄是否為「測站代號-最大風速」。',
        '檢查 K 至 M 欄級數、比例與預估理賠。',
        '檢查 O 欄 CODIS 缺漏備註。',
        '如有警告，保存 LOG 並依第 10 節處理。'
    )) { Add-Bullet ('□ ' + $item) }

    Add-Paragraph '附錄 A：快速操作摘要' -2
    Add-Table @('步驟','操作','確認重點') @(
        @('1','雙擊 P0019-WSGust.exe。','設定檔與資料位置正確。'),
        @('2','選擇開始、結束日期時間及是否手動調整。','開始時間不可晚於結束時間。'),
        @('3','遇到 CODIS 缺漏提示時決定是否繼續。','繼續者須檢查 O 欄及缺漏 Log。'),
        @('4','手動調整者修改 Excel 後保持開啟，再按「確定」。','勿手動關閉 Excel。'),
        @('5','等待進度達 100%。','畫面顯示總筆數、目前筆數及百分比。'),
        @('6','檢查自動開啟的保單 Excel。','核對 I 至 O 欄與 Log。')
    ) @(55,240,173)

    $toc.Update()
    foreach ($field in $doc.Fields) { $field.Update() | Out-Null }
    $doc.Repaginate()
    try {
        $doc.BuiltInDocumentProperties.Item('Title').Value = 'P0019-WSGust 使用者操作手冊'
        $doc.BuiltInDocumentProperties.Item('Subject').Value = '香蕉參數保險最大風速資料處理系統操作說明'
        $doc.BuiltInDocumentProperties.Item('Author').Value = '富邦產險'
    }
    catch {
        Write-Warning '無法寫入 Word 文件中繼資料，略過此非必要步驟。'
    }
    $doc.SaveAs2($outputDocx, 16)
    $doc.ExportAsFixedFormat($qaPdf, 17)
    $pageCount = $doc.ComputeStatistics(2)
    Write-Output "DOCX=$outputDocx"
    Write-Output "PDF=$qaPdf"
    Write-Output "Pages=$pageCount"
}
catch {
    Write-Error ("手冊產製失敗：{0}`n位置：{1}`n堆疊：{2}" -f $_.Exception.Message, $_.InvocationInfo.PositionMessage, $_.ScriptStackTrace)
    throw
}
finally {
    if ($null -ne $doc) {
        $doc.Close(0)
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($doc)
    }
    if ($null -ne $word) {
        $word.Quit()
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
