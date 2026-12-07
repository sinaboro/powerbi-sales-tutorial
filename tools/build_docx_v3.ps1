$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot   # repository folder (this script lives in tools\)
$lines = Get-Content "$root\content_v3.txt" -Encoding UTF8
$outDocx = "$root\PowerBI_실습_매출분석_교안_v3.docx"
$outPdf  = "$root\PowerBI_실습_매출분석_교안_v3.pdf"

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$doc = $word.Documents.Add()
$cm = 28.3465
$ps = $doc.PageSetup
$ps.PaperSize = 7          # A4
$ps.TopMargin = 2.2*$cm; $ps.BottomMargin = 2*$cm; $ps.LeftMargin = 2*$cm; $ps.RightMargin = 2*$cm
$ps.HeaderDistance = 1*$cm; $ps.FooterDistance = 0.9*$cm

# ---- Palette (Word colors are BGR) ----
$font   = '맑은 고딕'
$navy   = 0x5A2E1F   # #1F2E5A  banners, table header
$blue   = 0xC0702E   # #2E70C0  accents, step numbers
$h2col  = 0x8C4E1F   # #1F4E8C  section titles
$accent = 0xE2904A   # #4A90E2  banner accent bar
$stepLb = 0xF5C39C   # #9CC3F5  "STEP n." label on banner
$text   = 0x2B2B2B   # body text
$gray   = 0x6B6B6B   # captions, header/footer
$line   = 0xE6DCD5   # #D5DCE6  hairlines, table borders
$band   = 0xFBF7F4   # #F4F7FB  table banding
$tipBg  = 0xFBF4EE; $tipBar = $blue;     $tipLb = $blue
$warnBg = 0xE8F6FF; $warnBar = 0x1E8AE0; $warnLb = 0x0A65B9   # #FFF6E8 / #E08A1E / #B9650A
$codeBg = 0xFAF7F5; $codeBar = 0xA8978A
$conBg  = 0xF2F8EE; $conBar = 0x6A9E2E; $conLb = 0x4F7A1E   # #EEF8F2 / #2E9E6A / #1E7A4F  concept box
$purBg  = 0xFBF0F4; $purBar = 0x9B4F7A; $purLb = 0x7A3A5E   # #F4F0FB / #7A4F9B / #5E3A7A  purpose box (목적)
$auto   = -16777216

# ---- Styles (built-in ids: -1 Normal, -2 H1, -3 H2, -4 H3, -20 TOC1) ----
$st = $doc.Styles.Item(-1); $st.Font.Name = $font; $st.Font.Size = 10.5; $st.Font.Color = $text
$st.ParagraphFormat.SpaceAfter = 4; $st.ParagraphFormat.LineSpacingRule = 0

$h1 = $doc.Styles.Item(-2); $h1.Font.Name = $font; $h1.Font.Size = 17; $h1.Font.Bold = $true; $h1.Font.Color = 0xFFFFFF
$f = $h1.ParagraphFormat; $f.SpaceBefore = 0; $f.SpaceAfter = 16; $f.LeftIndent = 6; $f.RightIndent = 6; $f.KeepWithNext = $true
$f.Shading.BackgroundPatternColor = $navy
foreach ($b in -1,-3,-4) { $f.Borders.Item($b).LineStyle = 1; $f.Borders.Item($b).LineWidth = 6; $f.Borders.Item($b).Color = $navy }
$f.Borders.Item(-2).LineStyle = 1; $f.Borders.Item(-2).LineWidth = 48; $f.Borders.Item(-2).Color = $accent
$f.Borders.DistanceFromTop = 9; $f.Borders.DistanceFromBottom = 9; $f.Borders.DistanceFromLeft = 10; $f.Borders.DistanceFromRight = 6

$h2 = $doc.Styles.Item(-3); $h2.Font.Name = $font; $h2.Font.Size = 13.5; $h2.Font.Bold = $true; $h2.Font.Color = $h2col
$f = $h2.ParagraphFormat; $f.SpaceBefore = 16; $f.SpaceAfter = 8; $f.LeftIndent = 6; $f.KeepWithNext = $true
$f.Borders.Item(-2).LineStyle = 1; $f.Borders.Item(-2).LineWidth = 36; $f.Borders.Item(-2).Color = $blue
$f.Borders.Item(-3).LineStyle = 1; $f.Borders.Item(-3).LineWidth = 4;  $f.Borders.Item(-3).Color = $line
$f.Borders.DistanceFromLeft = 6; $f.Borders.DistanceFromBottom = 3

$h3 = $doc.Styles.Item(-4); $h3.Font.Name = $font; $h3.Font.Size = 11.5; $h3.Font.Bold = $true; $h3.Font.Color = $navy
$h3.ParagraphFormat.SpaceBefore = 10; $h3.ParagraphFormat.SpaceAfter = 4; $h3.ParagraphFormat.KeepWithNext = $true

$toc1 = $doc.Styles.Item(-20); $toc1.Font.Name = $font; $toc1.Font.Size = 11.5; $toc1.Font.Color = $text
$toc1.ParagraphFormat.SpaceBefore = 4; $toc1.ParagraphFormat.SpaceAfter = 8

$sel = $word.Selection
trap { Write-Output ("ERR line " + $_.InvocationInfo.ScriptLineNumber + ": " + $_.InvocationInfo.Line.Trim() + " | i=" + $i); try { $doc.Close(0); $word.Quit() } catch {}; break }

function Reset-Fmt { $sel.Style = $doc.Styles.Item(-1); $sel.ParagraphFormat.Reset(); $sel.Font.Reset() }
function Clear-Borders { foreach ($b in -1,-2,-3,-4) { $sel.ParagraphFormat.Borders.Item($b).LineStyle = 0 }; $sel.ParagraphFormat.Shading.BackgroundPatternColor = $auto }

$script:heads = New-Object System.Collections.ArrayList
function Add-Para([string]$txt, [int]$style = -1) {
  $sel.Style = $doc.Styles.Item($style)
  $start = $sel.Start
  $sel.TypeText($txt)
  if ($style -ne -1) { [void]$script:heads.Add(@($doc.Range($start, $sel.Start), $style)) }
  $sel.TypeParagraph()
}

# STEP banner: "STEP 3." in light blue, the rest in white
function Add-H1([string]$txt) {
  $sel.Style = $doc.Styles.Item(-2)
  if ($txt -match '^(STEP \d+\.|부록\.)\s*(.*)$') {
    $sel.Font.Color = $stepLb; $sel.TypeText($matches[1] + '  ')
    $sel.Font.Color = 0xFFFFFF; $sel.TypeText($matches[2])
  } else { $sel.TypeText($txt) }
  $sel.TypeParagraph()
  Reset-Fmt
}

function Add-Box([string]$txt, [int]$bg, [int]$bar, [int]$lbCol, [string]$label) {
  Reset-Fmt
  $sel.Font.Size = 10
  $sel.Font.Bold = $true; $sel.Font.Color = $lbCol; $sel.TypeText($label + '   ')
  $sel.Font.Bold = $false; $sel.Font.Color = $text
  $sel.TypeText($txt)
  # 글을 넣은 뒤 그 문단에 직접 서식을 준다 (Selection.ParagraphFormat은 가끔 통째로 무시됨)
  Format-BoxPara $sel.Paragraphs.Item(1) $bg $bar
  $sel.TypeParagraph()
  Reset-Fmt; Clear-Borders
}

function Format-BoxPara($p, [int]$bg, [int]$bar) {
  $p.LeftIndent = 10; $p.RightIndent = 4; $p.SpaceBefore = 6; $p.SpaceAfter = 8; $p.KeepTogether = $true
  $p.Shading.BackgroundPatternColor = $bg
  $p.Borders.Item(-2).LineStyle = 1; $p.Borders.Item(-2).LineWidth = 36; $p.Borders.Item(-2).Color = $bar
  # 위·아래·오른쪽은 배경색과 같은 여백용 선
  foreach ($bi in -1, -3, -4) {
    try { $b = $p.Borders.Item($bi); $b.LineStyle = 1; $b.LineWidth = 2; $b.Color = $bg } catch {}
  }
  $p.Borders.DistanceFromLeft = 8; $p.Borders.DistanceFromTop = 5; $p.Borders.DistanceFromBottom = 5; $p.Borders.DistanceFromRight = 6
}

function Add-Code([string[]]$code) {
  Reset-Fmt
  for ($k = 0; $k -lt $code.Count; $k++) {
    $p = $sel.ParagraphFormat
    $p.SpaceAfter = 0; $p.SpaceBefore = 0; $p.LeftIndent = 10; $p.RightIndent = 4
    $p.Shading.BackgroundPatternColor = $codeBg
    $p.Borders.Item(-2).LineStyle = 1; $p.Borders.Item(-2).LineWidth = 18; $p.Borders.Item(-2).Color = $codeBar
    $p.Borders.DistanceFromLeft = 8
    $sel.Font.Name = 'Consolas'; $sel.Font.Size = 9; $sel.Font.Color = 0x3A2A1A
    $t = $code[$k]; if ($t -eq '') { $t = ' ' }
    if ($t.TrimStart().StartsWith('//')) { $sel.Font.Color = 0x4F7A3C }   # DAX 주석은 초록빛 회색
    $sel.TypeText($t)
    $sel.TypeParagraph()
  }
  Reset-Fmt; Clear-Borders
  $sel.ParagraphFormat.SpaceBefore = 6
}

function Add-Image([string]$file, [double]$widthCm, [string]$caption) {
  Reset-Fmt
  $sel.ParagraphFormat.Alignment = 1
  $sel.ParagraphFormat.SpaceBefore = 4; $sel.ParagraphFormat.SpaceAfter = 2
  $sel.ParagraphFormat.KeepWithNext = $true
  $shape = $sel.InlineShapes.AddPicture("$root\images3\$file", $false, $true)
  $ratio = $shape.Height / $shape.Width
  $w = $widthCm * $cm
  $maxH = 21.5 * $cm
  if ($w * $ratio -gt $maxH) { $w = $maxH / $ratio }
  $shape.LockAspectRatio = -1
  $shape.Width = $w
  $shape.Borders.Enable = $true; $shape.Borders.OutsideLineStyle = 1; $shape.Borders.OutsideLineWidth = 6; $shape.Borders.OutsideColor = 0xD6CEC6
  $sel.TypeParagraph()
  $sel.ParagraphFormat.KeepWithNext = $false
  $sel.ParagraphFormat.Alignment = 1
  $sel.ParagraphFormat.SpaceBefore = 0; $sel.ParagraphFormat.SpaceAfter = 10
  $sel.Font.Size = 8.5; $sel.Font.Color = $gray
  $sel.TypeText('▲ ' + $caption)
  $sel.TypeParagraph()
  Reset-Fmt
}

function Format-Table($tbl, [bool]$header = $true) {
  $tbl.Borders.Enable = $true
  foreach ($b in -1,-2,-3,-4,-5,-6) { $tbl.Borders.Item($b).LineStyle = 1; $tbl.Borders.Item($b).LineWidth = 4; $tbl.Borders.Item($b).Color = $line }
  $tbl.Range.Font.Size = 9.5
  $tbl.Range.ParagraphFormat.SpaceAfter = 0
  $tbl.TopPadding = 3; $tbl.BottomPadding = 3; $tbl.LeftPadding = 5; $tbl.RightPadding = 5
  $tbl.Range.Cells.VerticalAlignment = 1
  $nR = $tbl.Rows.Count
  $start = 1
  if ($header) {
    $hdr = $tbl.Rows.Item(1)
    $hdr.Shading.BackgroundPatternColor = $navy
    $hdr.Range.Font.Color = 0xFFFFFF; $hdr.Range.Font.Bold = $true
    $hdr.HeadingFormat = -1
    $start = 2
  }
  for ($r = $start; $r -le $nR; $r++) { if ((($r - $start) % 2) -eq 1) { $tbl.Rows.Item($r).Shading.BackgroundPatternColor = $band } }
}

function Add-Table($rows) {
  Reset-Fmt
  $nR = $rows.Count; $nC = $rows[0].Count
  $tbl = $doc.Tables.Add($sel.Range, $nR, $nC)
  for ($r = 1; $r -le $nR; $r++) {
    for ($c = 1; $c -le $nC; $c++) {
      $val = ''; if ($c -le $rows[$r-1].Count) { $val = $rows[$r-1][$c-1] }
      $tbl.Cell($r, $c).Range.Text = $val
    }
  }
  Format-Table $tbl $true
  $tbl.AutoFitBehavior(1); $tbl.AutoFitBehavior(2)
  $sel.EndKey(6) | Out-Null   # cursor is in the paragraph Word keeps after the table
  Reset-Fmt
  $sel.ParagraphFormat.SpaceBefore = 8
}

function Add-Cover([string]$title, [string]$sub) {
  Reset-Fmt
  $sel.ParagraphFormat.SpaceAfter = 0; $sel.Font.Size = 6; $sel.TypeParagraph()
  # Navy title block (1x1 table)
  $tbl = $doc.Tables.Add($sel.Range, 1, 1)
  $tbl.Borders.Enable = $false
  $tbl.Cell(1,1).Shading.BackgroundPatternColor = $navy
  $tbl.TopPadding = 26; $tbl.BottomPadding = 26; $tbl.LeftPadding = 24; $tbl.RightPadding = 24
  $cr = $tbl.Cell(1,1).Range
  $cr.Text = "Power BI를 활용한 데이터 분석과 시각화 (심화)`r$title`r$sub"
  $cr.ParagraphFormat.Alignment = 0; $cr.ParagraphFormat.SpaceAfter = 6
  $p1 = $cr.Paragraphs.Item(1).Range; $p1.Font.Size = 11; $p1.Font.Color = $stepLb; $p1.Font.Bold = $true; $p1.ParagraphFormat.SpaceAfter = 14
  $p2 = $cr.Paragraphs.Item(2).Range; $p2.Font.Size = 30; $p2.Font.Color = 0xFFFFFF; $p2.Font.Bold = $true; $p2.ParagraphFormat.SpaceAfter = 8
  $p3 = $cr.Paragraphs.Item(3).Range; $p3.Font.Size = 15; $p3.Font.Color = 0xEADFD6; $p3.Font.Bold = $false
  $tbl.Cell(1,1).Borders.Item(-2).LineStyle = 1; $tbl.Cell(1,1).Borders.Item(-2).LineWidth = 48; $tbl.Cell(1,1).Borders.Item(-2).Color = $accent
  $sel.EndKey(6) | Out-Null
  Reset-Fmt
  $sel.ParagraphFormat.SpaceBefore = 22; $sel.ParagraphFormat.SpaceAfter = 4; $sel.ParagraphFormat.Alignment = 1
  $shape = $sel.InlineShapes.AddPicture("$root\images3\120_보고서_완성_전체현황.png", $false, $true)
  $shape.LockAspectRatio = -1; $shape.Width = 17 * $cm
  $shape.Borders.Enable = $true; $shape.Borders.OutsideLineStyle = 1; $shape.Borders.OutsideLineWidth = 6; $shape.Borders.OutsideColor = 0xD6CEC6
  $sel.TypeParagraph()
  $sel.ParagraphFormat.SpaceBefore = 0; $sel.ParagraphFormat.SpaceAfter = 22; $sel.ParagraphFormat.Alignment = 1
  $sel.Font.Size = 8.5; $sel.Font.Color = $gray; $sel.TypeText('▲ 완성 보고서 – 전체현황 페이지'); $sel.TypeParagraph()
  Reset-Fmt
  # Info table
  $info = @(
    @('결과물', '실습_매출분석.pbix – 연습 3페이지 + 전체현황 · 지역별 · 제품별 · 전월대비 + 도구 설명'),
    @('기준 버전', 'Power BI Desktop 2.160 (2026년 12월)'),
    @('실습 폴더', 'C:\PowerBI실습 (매출현황.xlsx, 연도별 2021~2024, Map\Korea_Simple.json)'),
    @('완성 파일', '완성_매출분석.pbix (막힐 때 비교용)')
  )
  $t2 = $doc.Tables.Add($sel.Range, $info.Count, 2)
  for ($r = 1; $r -le $info.Count; $r++) { $t2.Cell($r,1).Range.Text = $info[$r-1][0]; $t2.Cell($r,2).Range.Text = $info[$r-1][1] }
  $t2.Borders.Enable = $false
  $t2.Borders.Item(-1).LineStyle = 1; $t2.Borders.Item(-1).LineWidth = 12; $t2.Borders.Item(-1).Color = $navy
  $t2.Borders.Item(-3).LineStyle = 1; $t2.Borders.Item(-3).LineWidth = 12; $t2.Borders.Item(-3).Color = $navy
  $t2.Borders.Item(-5).LineStyle = 1; $t2.Borders.Item(-5).LineWidth = 4;  $t2.Borders.Item(-5).Color = $line
  $t2.Range.Font.Size = 10; $t2.Range.ParagraphFormat.SpaceAfter = 0
  $t2.TopPadding = 5; $t2.BottomPadding = 5; $t2.LeftPadding = 6
  $t2.Columns.Item(1).Width = 3 * $cm; $t2.Columns.Item(2).Width = 14 * $cm
  for ($r = 1; $r -le $info.Count; $r++) { $c = $t2.Cell($r,1); $c.Range.Font.Bold = $true; $c.Range.Font.Color = $h2col; $c.Shading.BackgroundPatternColor = $band }
  $sel.EndKey(6) | Out-Null
  Reset-Fmt
}

function Add-TocPage {
  Reset-Fmt
  # title styled like a banner but not Heading 1 (so it is not listed in the TOC)
  $p = $sel.ParagraphFormat
  $p.LeftIndent = 6; $p.RightIndent = 6; $p.SpaceAfter = 18
  $p.Shading.BackgroundPatternColor = $navy
  foreach ($b in -1,-3,-4) { $p.Borders.Item($b).LineStyle = 1; $p.Borders.Item($b).LineWidth = 6; $p.Borders.Item($b).Color = $navy }
  $p.Borders.Item(-2).LineStyle = 1; $p.Borders.Item(-2).LineWidth = 48; $p.Borders.Item(-2).Color = $accent
  $p.Borders.DistanceFromTop = 9; $p.Borders.DistanceFromBottom = 9; $p.Borders.DistanceFromLeft = 10
  $sel.Font.Size = 17; $sel.Font.Bold = $true; $sel.Font.Color = 0xFFFFFF
  $sel.TypeText('목차'); $sel.TypeParagraph()
  Reset-Fmt; Clear-Borders
  $sel.TypeParagraph()
  $sel.MoveUp(5, 1) | Out-Null
  $script:toc = $doc.TablesOfContents.Add($sel.Range, $true, 1, 1)
  $sel.EndKey(6) | Out-Null
  Reset-Fmt
}

$i = 0
while ($i -lt $lines.Count) {
  $ln = $lines[$i]
  if ($ln.StartsWith('TITLE|')) { $parts = $ln.Split('|'); Add-Cover $parts[1] $parts[2]; $i++; continue }
  if ($ln -eq 'TOC') { Add-TocPage; $i++; continue }
  if ($ln -eq 'PAGEBREAK') {
    # make the (empty) paragraph that carries the break tiny, so it never spills onto a blank page
    Reset-Fmt; Clear-Borders
    $sel.ParagraphFormat.SpaceBefore = 0; $sel.ParagraphFormat.SpaceAfter = 0
    $sel.ParagraphFormat.LineSpacingRule = 4; $sel.ParagraphFormat.LineSpacing = 1; $sel.Font.Size = 1
    $sel.InsertBreak(7); Reset-Fmt; $i++; continue
  }
  if ($ln.StartsWith('### ')) { Add-Para $ln.Substring(4) -4; Reset-Fmt; $i++; continue }
  if ($ln.StartsWith('## '))  { Add-Para $ln.Substring(3) -3; Reset-Fmt; $i++; continue }
  if ($ln.StartsWith('# '))   { Add-H1 $ln.Substring(2); $i++; continue }
  if ($ln.StartsWith('IMG|')) { $p = $ln.Split('|'); Add-Image $p[1] ([double]$p[2]) $p[3]; $i++; continue }
  if ($ln.StartsWith('> '))   { Add-Box $ln.Substring(2) $tipBg $tipBar $tipLb 'TIP'; $i++; continue }
  if ($ln.StartsWith('!! '))  { Add-Box $ln.Substring(3) $warnBg $warnBar $warnLb '주의'; $i++; continue }
  if ($ln.StartsWith('@@ '))  { Add-Box $ln.Substring(3) $purBg $purBar $purLb '목적'; $i++; continue }
  if ($ln.StartsWith('?? '))  { Add-Box $ln.Substring(3) $conBg $conBar $conLb '개념'; $i++; continue }
  if ($ln -eq 'CODE') {
    $code = @(); $i++
    while ($lines[$i] -ne 'END') { $code += $lines[$i]; $i++ }
    Add-Code $code; $i++; continue
  }
  if ($ln -eq 'TABLE') {
    $rows = New-Object System.Collections.ArrayList; $i++
    while ($i -lt $lines.Count -and $lines[$i].StartsWith('|')) {
      $cells = $lines[$i].Trim('|').Split('|'); [void]$rows.Add($cells); $i++
    }
    Add-Table $rows; continue
  }
  if ($ln.Trim() -eq '') { $i++; continue }
  # step lines starting with circled numbers -> hanging indent
  Reset-Fmt
  if ($ln -match '^[①②③④⑤⑥⑦⑧⑨⑩]') {
    $sel.ParagraphFormat.LeftIndent = 16; $sel.ParagraphFormat.FirstLineIndent = -16; $sel.ParagraphFormat.SpaceAfter = 5
    $sel.Font.Bold = $true; $sel.Font.Color = $blue; $sel.Font.Size = 11; $sel.TypeText($ln.Substring(0,1))
    $sel.Font.Bold = $false; $sel.Font.Color = $text; $sel.Font.Size = 10.5
    $sel.TypeText($ln.Substring(1)); $sel.TypeParagraph()
    Reset-Fmt
  } else {
    Add-Para $ln -1
  }
  $i++
}

# Re-apply section heading styles (a following table can reset the heading paragraph to Normal)
foreach ($h in $script:heads) { if ($h[0].Paragraphs.Item(1).Style.NameLocal -ne $doc.Styles.Item($h[1]).NameLocal) { $h[0].Paragraphs.Item(1).Style = $doc.Styles.Item($h[1]) } }

# Re-check TIP/주의/개념 boxes: Word occasionally drops a box's paragraph format, so paint it again
$boxCol = @{ 'TIP' = @($tipBg, $tipBar); '주의' = @($warnBg, $warnBar); '개념' = @($conBg, $conBar); '목적' = @($purBg, $purBar) }
$fixed = 0
foreach ($bp in $doc.Paragraphs) {
  $bt = $bp.Range.Text
  if ($bt -match '^(TIP|주의|개념|목적)   ' -and ($bp.Shading.BackgroundPatternColor -lt 0 -or $bp.LeftIndent -ne 10)) {
    $c = $boxCol[$matches[1]]; Format-BoxPara $bp $c[0] $c[1]; $fixed++
  }
}
if ($fixed) { Write-Output "re-painted boxes: $fixed" }

# ---- Header / footer ----
$sec = $doc.Sections.Item(1)
$sec.PageSetup.DifferentFirstPageHeaderFooter = -1
$hdr = $sec.Headers.Item(1)
$hdr.Range.Text = "Power BI 실습_매출분석 교안`t`tPower BI Desktop 2.160"
$hdr.Range.Font.Size = 8; $hdr.Range.Font.Color = $gray
$hb = $hdr.Range.ParagraphFormat.Borders.Item(-3); $hb.LineStyle = 1; $hb.LineWidth = 4; $hb.Color = $line
$ftr = $sec.Footers.Item(1)
$ftr.Range.Text = ''
$ftr.Range.ParagraphFormat.Alignment = 1
$ftr.Range.Fields.Add($ftr.Range, 33) | Out-Null   # wdFieldPage
$ftr.Range.Font.Size = 9; $ftr.Range.Font.Color = $gray; $ftr.Range.Font.Bold = $true

if ($script:toc) { $script:toc.Update() }
$doc.Repaginate()
if ($script:toc) { $script:toc.UpdatePageNumbers() }

$doc.SaveAs2($outDocx, 16)
$doc.ExportAsFixedFormat($outPdf, 17, $false, 0, 0, 0, 0, 0, $true, $true, 1)
$pages = $doc.ComputeStatistics(2)
$doc.Close(0)
$word.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
"done pages=$pages"
