$ErrorActionPreference = 'Stop'
$root = "C:\Users\user\AppData\Local\Claude-Data\claude_pzs8sxrjxfjjc\scratch-workspaces\e4ac0e07-2f03-4163-9ccc-18655d6b30c8\d1d20c1f-afeb-4209-a1e2-17b61d1d04cf\scratch-2026-12-05-dec2dd"
$lines = Get-Content "$root\content_v2.txt" -Encoding UTF8
$outDocx = "$root\PowerBI_매출분석_따라하기_교안_v2.docx"
$outPdf  = "$root\PowerBI_매출분석_따라하기_교안_v2.pdf"

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$doc = $word.Documents.Add()
$cm = 28.3465
$ps = $doc.PageSetup
$ps.PaperSize = 7          # A4
$ps.TopMargin = 2*$cm; $ps.BottomMargin = 2*$cm; $ps.LeftMargin = 2*$cm; $ps.RightMargin = 2*$cm

$font = '맑은 고딕'
$navy = 0x5A2E1F   # BGR for #1F2E5A
$blue = 0xC0702E   # BGR for #2E70C0
# Styles (built-in ids: -1 Normal, -2 H1, -3 H2, -4 H3)
$st = $doc.Styles.Item(-1); $st.Font.Name = $font; $st.Font.Size = 10.5; $st.ParagraphFormat.SpaceAfter = 4; $st.ParagraphFormat.LineSpacingRule = 0
$h1 = $doc.Styles.Item(-2); $h1.Font.Name = $font; $h1.Font.Size = 18; $h1.Font.Bold = $true; $h1.Font.Color = $navy; $h1.ParagraphFormat.SpaceBefore = 6; $h1.ParagraphFormat.SpaceAfter = 10
$h1.ParagraphFormat.Borders.Item(-3).LineStyle = 1; $h1.ParagraphFormat.Borders.Item(-3).LineWidth = 18; $h1.ParagraphFormat.Borders.Item(-3).Color = $blue
$h2 = $doc.Styles.Item(-3); $h2.Font.Name = $font; $h2.Font.Size = 14; $h2.Font.Bold = $true; $h2.Font.Color = $blue; $h2.ParagraphFormat.SpaceBefore = 14; $h2.ParagraphFormat.SpaceAfter = 6
$h3 = $doc.Styles.Item(-4); $h3.Font.Name = $font; $h3.Font.Size = 12; $h3.Font.Bold = $true; $h3.Font.Color = $navy

$sel = $word.Selection
trap { Write-Output ("ERR line " + $_.InvocationInfo.ScriptLineNumber + ": " + $_.InvocationInfo.Line.Trim() + " | i=" + $i); try { $doc.Close(0); $word.Quit() } catch {}; break }

function Add-Para([string]$text, [int]$style = -1) {
  $sel.Style = $doc.Styles.Item($style)
  $sel.TypeText($text)
  $sel.TypeParagraph()
}
function Reset-Fmt { $sel.Style = $doc.Styles.Item(-1); $sel.ParagraphFormat.Reset(); $sel.Font.Reset() }

function Add-Box([string]$text, [int]$bg, [int]$border, [string]$label) {
  Reset-Fmt
  $p = $sel.ParagraphFormat
  $p.LeftIndent = 6; $p.RightIndent = 6; $p.SpaceBefore = 4; $p.SpaceAfter = 8
  $p.Shading.BackgroundPatternColor = $bg
  foreach ($b in -1,-2,-3,-4) { $p.Borders.Item($b).LineStyle = 1; $p.Borders.Item($b).Color = $border; $p.Borders.Item($b).LineWidth = 6 }
  $sel.Font.Size = 10
  $sel.Font.Bold = $true; $sel.TypeText($label + ' '); $sel.Font.Bold = $false
  $sel.TypeText($text)
  $sel.TypeParagraph()
  Reset-Fmt
  foreach ($b in -1,-2,-3,-4) { $sel.ParagraphFormat.Borders.Item($b).LineStyle = 0 }
  $sel.ParagraphFormat.Shading.BackgroundPatternColor = -16777216
}

function Add-Code([string[]]$code) {
  Reset-Fmt
  for ($k = 0; $k -lt $code.Count; $k++) {
    $p = $sel.ParagraphFormat
    $p.SpaceAfter = 0; $p.SpaceBefore = 0; $p.LeftIndent = 6
    $p.Shading.BackgroundPatternColor = 0xF5F2EF
    $sel.Font.Name = 'Consolas'; $sel.Font.Size = 9
    $t = $code[$k]; if ($t -eq '') { $t = ' ' }
    $sel.TypeText($t)
    $sel.TypeParagraph()
  }
  Reset-Fmt
  $sel.ParagraphFormat.Shading.BackgroundPatternColor = -16777216
  $sel.ParagraphFormat.SpaceAfter = 6
}

function Add-Image([string]$file, [double]$widthCm, [string]$caption) {
  Reset-Fmt
  $sel.ParagraphFormat.Alignment = 1
  $sel.ParagraphFormat.KeepWithNext = $true
  $shape = $sel.InlineShapes.AddPicture("$root\images2\$file", $false, $true)
  $ratio = $shape.Height / $shape.Width
  $w = $widthCm * $cm
  $maxH = 22 * $cm
  if ($w * $ratio -gt $maxH) { $w = $maxH / $ratio }
  $shape.LockAspectRatio = -1
  $shape.Width = $w
  $shape.Borders.Enable = $true; $shape.Borders.OutsideLineStyle = 1; $shape.Borders.OutsideColor = 0xBFBFBF
  $sel.TypeParagraph()
  $sel.ParagraphFormat.KeepWithNext = $false
  $sel.ParagraphFormat.Alignment = 1
  $sel.Font.Size = 9; $sel.Font.Color = 0x595959; $sel.Font.Italic = $false
  $sel.TypeText('▲ ' + $caption)
  $sel.TypeParagraph()
  Reset-Fmt
}

function Add-Table($rows) {
  Reset-Fmt
  $nR = $rows.Count; $nC = $rows[0].Count
  $tbl = $doc.Tables.Add($sel.Range, $nR, $nC)
  $tbl.Borders.Enable = $true
  $tbl.Range.Font.Size = 9.5
  $tbl.Range.ParagraphFormat.SpaceAfter = 0
  $tbl.TopPadding = 2; $tbl.BottomPadding = 2
  for ($r = 1; $r -le $nR; $r++) {
    for ($c = 1; $c -le $nC; $c++) {
      $val = ''; if ($c -le $rows[$r-1].Count) { $val = $rows[$r-1][$c-1] }
      $tbl.Cell($r, $c).Range.Text = $val
    }
  }
  $hdr = $tbl.Rows.Item(1)
  $hdr.Shading.BackgroundPatternColor = $navy
  $hdr.Range.Font.Color = 0xFFFFFF; $hdr.Range.Font.Bold = $true
  $hdr.HeadingFormat = -1
  $tbl.AutoFitBehavior(1); $tbl.AutoFitBehavior(2)
  $sel.EndKey(6) | Out-Null
  $sel.TypeParagraph()
}

$i = 0
while ($i -lt $lines.Count) {
  $ln = $lines[$i]
  if ($ln.StartsWith('TITLE|')) {
    $parts = $ln.Split('|')
    Reset-Fmt
    for ($k=0; $k -lt 8; $k++) { $sel.TypeParagraph() }
    $sel.ParagraphFormat.Alignment = 1
    $sel.Font.Size = 14; $sel.Font.Color = $blue; $sel.TypeText('Power BI를 활용한 데이터 분석과 시각화 (심화)'); $sel.TypeParagraph()
    $sel.ParagraphFormat.Alignment = 1
    $sel.Font.Size = 30; $sel.Font.Bold = $true; $sel.Font.Color = $navy; $sel.TypeText($parts[1]); $sel.TypeParagraph()
    $sel.ParagraphFormat.Alignment = 1
    $sel.Font.Size = 18; $sel.Font.Bold = $false; $sel.Font.Color = 0x404040; $sel.TypeText($parts[2]); $sel.TypeParagraph()
    $sel.TypeParagraph()
    Reset-Fmt
    $sel.ParagraphFormat.Alignment = 1
    $shape = $sel.InlineShapes.AddPicture("$root\images2\66_전체현황_완성.png", $false, $true)
    $shape.LockAspectRatio = -1; $shape.Width = 15 * $cm
    $shape.Borders.Enable = $true; $shape.Borders.OutsideLineStyle = 1; $shape.Borders.OutsideColor = 0xBFBFBF
    $sel.TypeParagraph()
    $sel.TypeParagraph()
    $sel.ParagraphFormat.Alignment = 1
    $sel.Font.Size = 11; $sel.Font.Color = 0x595959
    $sel.TypeText('Power BI Desktop 2.160 기준   |   실습 파일: 매출현황.xlsx, 연도별 폴더, Map\Korea_Simple.json'); $sel.TypeParagraph()
    Reset-Fmt
    $i++; continue
  }
  if ($ln -eq 'PAGEBREAK') { $sel.InsertBreak(7); $i++; continue }
  if ($ln.StartsWith('### ')) { Add-Para $ln.Substring(4) -4; $i++; continue }
  if ($ln.StartsWith('## '))  { Add-Para $ln.Substring(3) -3; $i++; continue }
  if ($ln.StartsWith('# '))   { Add-Para $ln.Substring(2) -2; $i++; continue }
  if ($ln.StartsWith('IMG|')) { $p = $ln.Split('|'); Add-Image $p[1] ([double]$p[2]) $p[3]; $i++; continue }
  if ($ln.StartsWith('> '))   { Add-Box $ln.Substring(2) 0xFDF5EA 0xE0B07A '💡'; $i++; continue }
  if ($ln.StartsWith('!! '))  { Add-Box $ln.Substring(3) 0xE8EEFD 0x5B6BE0 '⚠'; $i++; continue }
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
    $sel.ParagraphFormat.LeftIndent = 14; $sel.ParagraphFormat.FirstLineIndent = -14
    $sel.Font.Bold = $true; $sel.Font.Color = $blue; $sel.TypeText($ln.Substring(0,1)); $sel.Font.Bold = $false; $sel.Font.Color = -16777216
    $sel.TypeText($ln.Substring(1)); $sel.TypeParagraph()
    Reset-Fmt
  } else {
    Add-Para $ln -1
  }
  $i++
}

# Page numbers in footer
$sec = $doc.Sections.Item(1)
$ftr = $sec.Footers.Item(1)
$ftr.PageNumbers.Add(1, $true) | Out-Null
$hdr = $sec.Headers.Item(1)
$hdr.Range.Text = 'Power BI 심화 – 매출분석 따라하기 교안 v2'
$hdr.Range.Font.Size = 8; $hdr.Range.Font.Color = 0x808080; $hdr.Range.ParagraphFormat.Alignment = 2
$sec.PageSetup.DifferentFirstPageHeaderFooter = -1

$doc.SaveAs2($outDocx, 16)
$doc.SaveAs2($outPdf, 17)
$pages = $doc.ComputeStatistics(2)
$doc.Close(0)
$word.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
"done pages=$pages"
