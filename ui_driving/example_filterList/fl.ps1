# fl.ps1 - drive the filterList TestHost over the Running Object Table.
#
#   . .\fl.ps1                 # dot-source: defines Start-FL / Connect-FL / drv / Stop-FL
#   Start-FL                   # launch TestHost.exe (if not running) and connect
#   drv Load 10000              # -> ms
#   drv TypeText "taco"         # -> ms (real WM_CHAR path, waits for idle)
#   drv Info
#
# Works from 64-bit or 32-bit PowerShell (IDispatch marshals across bitness).

$script:FLRotName = "filterList.TestHost"
$script:FLExe = Join-Path $PSScriptRoot "TestHost.exe"

if (-not ("FLRot" -as [type])) {
Add-Type -TypeDefinition @"
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
public static class FLRot {
    [DllImport("ole32.dll")] static extern int GetRunningObjectTable(int r, out IRunningObjectTable rot);
    [DllImport("ole32.dll")] static extern int CreateBindCtx(int r, out IBindCtx ctx);
    public static List<string> Names() {
        var res = new List<string>();
        IRunningObjectTable rot; IEnumMoniker em; IBindCtx ctx;
        GetRunningObjectTable(0, out rot); rot.EnumRunning(out em); CreateBindCtx(0, out ctx);
        var m = new IMoniker[1];
        while (em.Next(1, m, IntPtr.Zero) == 0) { string n; m[0].GetDisplayName(ctx, null, out n); res.Add(n); }
        return res;
    }
    public static object Get(string contains) {
        IRunningObjectTable rot; IEnumMoniker em; IBindCtx ctx;
        GetRunningObjectTable(0, out rot); rot.EnumRunning(out em); CreateBindCtx(0, out ctx);
        var m = new IMoniker[1];
        while (em.Next(1, m, IntPtr.Zero) == 0) {
            string n; m[0].GetDisplayName(ctx, null, out n);
            if (n.IndexOf(contains, StringComparison.OrdinalIgnoreCase) >= 0) { object o; rot.GetObject(m[0], out o); return o; }
        }
        return null;
    }
}
"@
}

if (-not ("FLWin" -as [type])) {
Add-Type @"
using System;using System.Text;using System.Runtime.InteropServices;
public static class FLWin{public delegate bool EP(IntPtr h,IntPtr l);
[DllImport("user32")]static extern bool EnumWindows(EP f,IntPtr l);
[DllImport("user32")]static extern int GetWindowThreadProcessId(IntPtr h,out int pid);
[DllImport("user32",CharSet=CharSet.Auto)]static extern int GetWindowText(IntPtr h,StringBuilder s,int n);
public static string Titles(int pid){var sb=new StringBuilder();EnumWindows((h,l)=>{int p;GetWindowThreadProcessId(h,out p);if(p==pid){var t=new StringBuilder(512);GetWindowText(h,t,512);if(t.Length>0)sb.AppendLine(t.ToString());}return true;},IntPtr.Zero);return sb.ToString();}}
"@
}

# capture the TestHost form to a png (PrintWindow, works even if covered)
function Save-FLShot([string]$Path = (Join-Path $PSScriptRoot "shot.png")) {
    if (-not ("FLShot" -as [type])) {
        Add-Type -ReferencedAssemblies System.Drawing @"
using System;using System.Drawing;using System.Runtime.InteropServices;
public static class FLShot{
[DllImport("user32")]static extern bool PrintWindow(IntPtr h,IntPtr dc,uint f);
[DllImport("user32",CharSet=CharSet.Auto)]public static extern IntPtr FindWindow(string c,string t);
[DllImport("user32")]static extern bool GetWindowRect(IntPtr h,out RECT r);
public struct RECT{public int L,T,R,B;}
public static void Save(IntPtr h,string p){RECT r;GetWindowRect(h,out r);var b=new Bitmap(r.R-r.L,r.B-r.T);
using(var g=Graphics.FromImage(b)){var dc=g.GetHdc();PrintWindow(h,dc,2);g.ReleaseHdc(dc);}b.Save(p);}}
"@
    }
    # MainWindowHandle is the hidden ThunderRT6Main window, ask the driver for the form
    $h = [IntPtr][int](drv FormHwnd)
    [FLShot]::Save($h, $Path); $Path
}

# top level window titles of TestHost (form caption carries ROT status; also reveals stray MsgBoxes)
function Get-FLTitles { Get-Process TestHost -EA 0 | % { [FLWin]::Titles($_.Id) } }

function Connect-FL {
    $script:FL = [FLRot]::Get($script:FLRotName)
    if (-not $script:FL) { throw "TestHost not found in ROT ($script:FLRotName)" }
    drv Ping
}

function Start-FL([switch]$Fresh) {
    if ($Fresh) { Stop-FL }
    if (-not [FLRot]::Get($script:FLRotName)) {
        Start-Process $script:FLExe | Out-Null
        $t = [Diagnostics.Stopwatch]::StartNew()
        while (-not [FLRot]::Get($script:FLRotName)) {
            if ($t.ElapsedMilliseconds -gt 10000) { throw "TestHost did not register in ROT" }
            Start-Sleep -Milliseconds 100
        }
    }
    Connect-FL
}

function Stop-FL {
    try { if ($script:FL) { drv Quit } } catch {}
    $script:FL = $null
    Start-Sleep -Milliseconds 300
    Get-Process TestHost -ErrorAction SilentlyContinue | Stop-Process -Force
}

# drv <Method> [args...]  - late-bound IDispatch call
function drv {
    param([Parameter(Mandatory)][string]$Method, [Parameter(ValueFromRemainingArguments)]$Args2)
    if (-not $script:FL) { Connect-FL | Out-Null }
    $a = @()
    if ($null -ne $Args2) {   # not "if ($Args2)": a lone "" arg is falsy
        # unwrap PSObjects (eg $_ from a pipeline) or COM sees a type mismatch
        $a = @($Args2 | % { if ($_ -is [psobject]) { $_.psobject.BaseObject } else { $_ } })
    }
    [System.__ComObject].InvokeMember($Method, [Reflection.BindingFlags]::InvokeMethod, $null, $script:FL, $a)
}
