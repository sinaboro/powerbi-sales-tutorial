Add-Type @"
using System; using System.Runtime.InteropServices;
public class W5 { [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h); [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h,int c); [DllImport("user32.dll")] public static extern void keybd_event(byte b,byte s,uint f,UIntPtr e);}
"@
$h=(Get-Process -Id 27820).MainWindowHandle; [W5]::keybd_event(0x12,0,0,[UIntPtr]::Zero); [W5]::keybd_event(0x12,0,2,[UIntPtr]::Zero); [W5]::ShowWindow($h,3)|Out-Null; [W5]::SetForegroundWindow($h)|Out-Null
