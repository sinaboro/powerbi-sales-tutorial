param([string]$name, [string]$crop = "", [string[]]$box = @(), [int]$procId = 0, [int]$maxW = 1400, [switch]$screen, [string[]]$scr = @(), [string[]]$mask = @())
# Usage: shot.ps1 -name 01_x -crop "x,y,w,h" -box "x,y,w,h,1","x,y,w,h,2"   (coords in 1456x819 click frame)
# Captures Power BI window (PrintWindow) or whole screen (-screen), draws red boxes + numbered badges, crops, scales.
Add-Type -AssemblyName System.Drawing
Add-Type @"
using System; using System.Runtime.InteropServices;
public class PW2 {
 [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
 [DllImport("user32.dll")] public static extern int GetSystemMetrics(int i);
 [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr dc, uint f);
 [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
 [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
 [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L,T,R,B; }
}
"@
[PW2]::SetProcessDPIAware() | Out-Null
if ($procId -eq 0) { $procId = (Get-Process PBIDesktop | Sort-Object StartTime -Descending | Select-Object -First 1).Id }
Add-Type -AssemblyName System.Windows.Forms
$mh0 = (Get-Process -Id $procId).MainWindowHandle
$scrn = [System.Windows.Forms.Screen]::FromHandle($mh0)
$mx = $scrn.Bounds.X; $my = $scrn.Bounds.Y
$sw = $scrn.Bounds.Width; $sh = $scrn.Bounds.Height; $f = $sw / 1456.0
# Screen-space bitmap (full screen size) so click coords map directly
$bmp = New-Object Drawing.Bitmap $sw, $sh
$g = [Drawing.Graphics]::FromImage($bmp); $g.Clear([Drawing.Color]::White)
if ($screen) {
  $g.CopyFromScreen($mx, $my, 0, 0, (New-Object Drawing.Size $sw, $sh))
} else {
  # Render every visible top-level window of the process (main + dialogs) at its screen position, bottom to top
  Add-Type @"
using System; using System.Text; using System.Collections.Generic; using System.Runtime.InteropServices;
public class EW2 { public delegate bool P(IntPtr h, IntPtr l);
[DllImport("user32.dll")] public static extern bool EnumWindows(P p, IntPtr l);
[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
[DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
public static List<IntPtr> Get(uint pid){ var r=new List<IntPtr>(); EnumWindows((h,l)=>{ uint p; GetWindowThreadProcessId(h,out p); if(p==pid && IsWindowVisible(h)) r.Add(h); return true; }, IntPtr.Zero); return r; } }
"@
  Add-Type @"
using System; using System.Text; using System.Runtime.InteropServices;
public class WT2 { [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder s, int n); }
"@
  function Test-MainPBI($h, $mh) { $sb = New-Object Text.StringBuilder 256; [WT2]::GetWindowText($h, $sb, 256) | Out-Null; return ($h -ne $mh -and $sb.ToString() -like '*Power BI Desktop*') }
  $hs = [EW2]::Get([uint32]$procId)
  [array]::Reverse($hs)   # EnumWindows is top->bottom; draw bottom first
  # If Power Query editor is open, skip the main report window (it would be painted over the editor)
  $pq = (Get-Process -Id $procId).MainWindowTitle -like '*Power Query*'
  if ($pq) { $mh = (Get-Process -Id $procId).MainWindowHandle; $hs = @($hs | ? { -not (Test-MainPBI $_ $mh) }) }
  $fg = [PW2]::GetForegroundWindow()
  if ($hs -contains $fg) { $hs = @($hs | ? { $_ -ne $fg }) + @($fg) }   # foreground window always on top
  foreach ($h in $hs) {
    $r = New-Object PW2+RECT; [PW2]::GetWindowRect($h, [ref]$r) | Out-Null
    $ww = $r.R - $r.L; $wh = $r.B - $r.T
    if ($ww -lt 50 -or $wh -lt 30) { continue }
    $wb = New-Object Drawing.Bitmap $ww, $wh
    $wg = [Drawing.Graphics]::FromImage($wb); $dc = $wg.GetHdc(); [PW2]::PrintWindow($h, $dc, 2) | Out-Null; $wg.ReleaseHdc($dc); $wg.Dispose()
    $g.DrawImage($wb, $r.L - $mx, $r.T - $my, $ww, $wh); $wb.Dispose()
  }
}
# Overlay regions copied from the real screen (for popup menus PrintWindow misses)
foreach ($s in $scr) { if ($s -eq '') { continue }; $q = $s.Split(','); $sx=[int]([double]$q[0]*$f); $sy=[int]([double]$q[1]*$f); $swd=[int]([double]$q[2]*$f); $sht=[int]([double]$q[3]*$f)
  $g.CopyFromScreen($sx + $mx, $sy + $my, $sx, $sy, (New-Object Drawing.Size $swd, $sht)) }
foreach ($m in $mask) { if ($m -eq '') { continue }; $q = $m.Split(','); $g.FillRectangle([Drawing.Brushes]::WhiteSmoke, [float]([double]$q[0]*$f), [float]([double]$q[1]*$f), [float]([double]$q[2]*$f), [float]([double]$q[3]*$f)) }
# Annotations
$red = [Drawing.Color]::FromArgb(230, 220, 30, 30)
$pen = New-Object Drawing.Pen $red, ([float](4 * $f / 2.6))
$fontSize = [float](13 * $f / 2.6 * 2.2)
$font = New-Object Drawing.Font 'Arial', $fontSize, ([Drawing.FontStyle]::Bold), ([Drawing.GraphicsUnit]::Pixel)
$g.SmoothingMode = 'AntiAlias'
foreach ($b in $box) {
  $p = $b.Split(','); $x = [double]$p[0]*$f; $y = [double]$p[1]*$f; $w = [double]$p[2]*$f; $hh = [double]$p[3]*$f
  $g.DrawRectangle($pen, [float]$x, [float]$y, [float]$w, [float]$hh)
  if ($p.Count -ge 5 -and $p[4] -ne '') {
    $d = [float]($fontSize * 1.5)
    $cx = [float]($x - $d * 0.55); $cy = [float]($y - $d * 0.55)
    if ($cx -lt 0) { $cx = 0 }; if ($cy -lt 0) { $cy = 0 }
    $g.FillEllipse((New-Object Drawing.SolidBrush $red), $cx, $cy, $d, $d)
    $sf = New-Object Drawing.StringFormat; $sf.Alignment = 'Center'; $sf.LineAlignment = 'Center'
    $g.DrawString($p[4], $font, [Drawing.Brushes]::White, (New-Object Drawing.RectangleF $cx, $cy, $d, $d), $sf)
  }
}
$g.Dispose()
if ($crop -ne "") { $c = $crop.Split(','); $cx = [int]([double]$c[0]*$f); $cy = [int]([double]$c[1]*$f); $cw = [int]([double]$c[2]*$f); $ch = [int]([double]$c[3]*$f) }
else { $cx = 0; $cy = 0; $cw = $sw; $ch = [int](792*$f) }
if ($cx + $cw -gt $sw) { $cw = $sw - $cx }; if ($cy + $ch -gt $sh) { $ch = $sh - $cy }
$out = $bmp.Clone((New-Object Drawing.Rectangle $cx, $cy, $cw, $ch), $bmp.PixelFormat); $bmp.Dispose()
if ($cw -gt $maxW) { $nw = $maxW; $nh = [int]($ch * $maxW / $cw); $b2 = New-Object Drawing.Bitmap $nw, $nh; $g2 = [Drawing.Graphics]::FromImage($b2); $g2.InterpolationMode = 'HighQualityBicubic'; $g2.DrawImage($out, 0, 0, $nw, $nh); $g2.Dispose(); $out.Dispose(); $out = $b2 }
$dir = Join-Path (Split-Path -Parent $PSScriptRoot) "images3"   # repository images2 folder
New-Item -ItemType Directory -Force $dir | Out-Null
$out.Save("$dir\$name.png", [Drawing.Imaging.ImageFormat]::Png); $out.Dispose()
"saved $name"
