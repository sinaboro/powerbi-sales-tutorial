param([string]$title = 'Power Query')
# Bring the Power BI window whose title contains $title to the front (maximized) on the Power BI monitor
Add-Type @"
using System; using System.Text; using System.Collections.Generic; using System.Runtime.InteropServices;
public class FW3 { public delegate bool P(IntPtr h, IntPtr l);
[DllImport("user32.dll")] public static extern bool EnumWindows(P p, IntPtr l);
[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
[DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
[DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
[DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
[DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h,int c);
[DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h, IntPtr a, int x,int y,int cx,int cy,uint f);
[DllImport("user32.dll")] public static extern void keybd_event(byte b,byte s,uint f,UIntPtr e);
public static List<IntPtr> Get(uint pid, string t){ var r=new List<IntPtr>(); EnumWindows((h,l)=>{ uint p; GetWindowThreadProcessId(h,out p); if(p==pid && IsWindowVisible(h)){ var sb=new StringBuilder(256); GetWindowText(h,sb,256); if(sb.ToString().Contains(t)) r.Add(h);} return true; }, IntPtr.Zero); return r; } }
"@
$id = (Get-Process PBIDesktop | Sort-Object StartTime -Descending | Select-Object -First 1).Id
foreach ($h in [FW3]::Get([uint32]$id, $title)) {
  [FW3]::ShowWindow($h, 9) | Out-Null; [FW3]::SetWindowPos($h, [IntPtr]::Zero, 2000, 50, 1600, 900, 0x0040) | Out-Null; [FW3]::ShowWindow($h, 3) | Out-Null
  [FW3]::keybd_event(0x12,0,0,[UIntPtr]::Zero); [FW3]::keybd_event(0x12,0,2,[UIntPtr]::Zero); [FW3]::SetForegroundWindow($h) | Out-Null; "front $h"
}
