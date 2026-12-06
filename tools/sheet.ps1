param([string]$dir, [string]$out, [int]$from, [int]$to)
Add-Type -AssemblyName System.Drawing
$files = Get-ChildItem $dir -Filter *.png | ? { $n = [int]($_.Name.Substring(0,2) -replace '\D',''); if ($_.Name -match '^(\d+)') { $n = [int]$matches[1] }; $n -ge $from -and $n -le $to } | sort Name
$cw = 420; $ch = 420; $cols = 5; $rows = [math]::Ceiling($files.Count / $cols)
$bmp = New-Object Drawing.Bitmap ($cw*$cols), ($ch*$rows); $g = [Drawing.Graphics]::FromImage($bmp); $g.Clear([Drawing.Color]::DarkGray)
$font = New-Object Drawing.Font 'Arial', 14, ([Drawing.FontStyle]::Bold)
$i = 0
foreach ($f in $files) { $im = [Drawing.Image]::FromFile($f.FullName); $sc = [math]::Min(($cw-10)/$im.Width, ($ch-30)/$im.Height)
  $x = ($i % $cols)*$cw + 5; $y = [math]::Floor($i / $cols)*$ch + 25
  $g.DrawImage($im, $x, $y, [int]($im.Width*$sc), [int]($im.Height*$sc)); $im.Dispose()
  $g.DrawString($f.BaseName, $font, [Drawing.Brushes]::Yellow, $x, $y-22); $i++ }
$bmp.Save($out); "ok $($files.Count)"
