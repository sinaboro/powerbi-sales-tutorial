param([string]$name, [double]$x=0, [double]$y=0, [double]$w=0, [double]$h=0, [int]$procId=27820)
# Captures the Power BI window via PrintWindow (no overlays). Optional crop in click-coordinate frame (1456x819).
Add-Type -AssemblyName System.Drawing
Add-Type @"
using System; using System.Runtime.InteropServices;
public class PW {
 [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
 [DllImport("user32.dll")] public static extern int GetSystemMetrics(int i);
 [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr dc, uint f);
 [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
 [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L,T,R,B; }
}
"@
[PW]::SetProcessDPIAware() | Out-Null
$sw=[PW]::GetSystemMetrics(0); $f = $sw / 1456.0
$hwnd=(Get-Process -Id $procId).MainWindowHandle
$r=New-Object PW+RECT; [PW]::GetWindowRect($hwnd,[ref]$r) | Out-Null
$ww=$r.R-$r.L; $wh=$r.B-$r.T
$full=New-Object Drawing.Bitmap $ww,$wh
$g=[Drawing.Graphics]::FromImage($full); $dc=$g.GetHdc(); [PW]::PrintWindow($hwnd,$dc,2) | Out-Null; $g.ReleaseHdc($dc); $g.Dispose()
$out = "C:\Users\user\AppData\Local\Claude-Data\claude_pzs8sxrjxfjjc\scratch-workspaces\e4ac0e07-2f03-4163-9ccc-18655d6b30c8\d1d20c1f-afeb-4209-a1e2-17b61d1d04cf\scratch-2026-12-05-dec2dd\images"
New-Item -ItemType Directory -Force $out | Out-Null
# window origin offset (maximized windows have negative L/T)
$ox=-$r.L; $oy=-$r.T
if ($w -eq 0) { $px=$ox; $py=$oy; $pw=[Math]::Min($sw,$ww-$ox); $ph=[Math]::Min([int](790*$f),$wh-$oy) }
else { $px=[int]($x*$f)+$ox; $py=[int]($y*$f)+$oy; $pw=[int]($w*$f); $ph=[int]($h*$f) }
$crop=$full.Clone((New-Object Drawing.Rectangle $px,$py,$pw,$ph), $full.PixelFormat); $full.Dispose()
$maxW=1600
if ($pw -gt $maxW) { $nw=$maxW; $nh=[int]($ph*$maxW/$pw); $b2=New-Object Drawing.Bitmap $nw,$nh; $g2=[Drawing.Graphics]::FromImage($b2); $g2.InterpolationMode='HighQualityBicubic'; $g2.DrawImage($crop,0,0,$nw,$nh); $g2.Dispose(); $crop.Dispose(); $crop=$b2 }
$crop.Save("$out\$name.png", [Drawing.Imaging.ImageFormat]::Png)
"saved $name.png  win=$($r.L),$($r.T),$ww x $wh"
$crop.Dispose()

