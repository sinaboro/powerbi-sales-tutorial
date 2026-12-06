param([string]$name, [double]$vx, [double]$vy, [double]$vw, [double]$vh, [double]$py0=95, [double]$ph=480)
# Capture a visual region + the 시각화 pane and compose side by side.
$c = Join-Path $PSScriptRoot "cap.ps1"
& $c -name "_tmp_v" -x $vx -y $vy -w $vw -h $vh | Out-Null
& $c -name "_tmp_p" -x 1245 -y $py0 -w 110 -h $ph | Out-Null
Add-Type -AssemblyName System.Drawing
$dir = Join-Path (Split-Path -Parent $PSScriptRoot) "images2"
$v=[Drawing.Image]::FromFile("$dir\_tmp_v.png"); $p=[Drawing.Image]::FromFile("$dir\_tmp_p.png")
$gap=30; $W=$v.Width+$gap+$p.Width; $H=[Math]::Max($v.Height,$p.Height)
$b=New-Object Drawing.Bitmap $W,$H; $g=[Drawing.Graphics]::FromImage($b); $g.Clear([Drawing.Color]::White)
$g.DrawImage($v,0,0,$v.Width,$v.Height); $g.DrawImage($p,$v.Width+$gap,0,$p.Width,$p.Height)
$pen=New-Object Drawing.Pen ([Drawing.Color]::FromArgb(200,200,200)),2; $g.DrawRectangle($pen,$v.Width+$gap,0,$p.Width-1,$p.Height-1)
$g.Dispose(); $v.Dispose(); $p.Dispose()
$b.Save("$dir\$name.png",[Drawing.Imaging.ImageFormat]::Png); $b.Dispose()
Remove-Item "$dir\_tmp_v.png","$dir\_tmp_p.png"
"saved $name"
