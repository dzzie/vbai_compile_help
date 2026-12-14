# rot_client.ps1 - drive a VB6 app that registered an automation object in the Running Object Table
# (CRemotelyScriptable.RegisterObj). Dot-source it, point it at your exe, call methods late bound.
#
#   . .\rot_client.ps1
#   Set-AppTarget -Exe .\template\AppHost.exe -RotName "vbai.AppHost"
#   Start-App                       # launches exe if not registered yet, waits for ROT, connects
#   drv Ping
#   drv TypeText "hello" $true      # -> ms
#   drv Items
#   Get-AppTitles                   # caption carries ROT status; extra "<App.Title>" windows = MsgBox!
#   Save-AppShot                    # png of the form (PrintWindow, works when covered)
#   Stop-App
#
# Works from 64 bit or 32 bit PowerShell: IDispatch marshals across the bitness boundary.
# Child powershell processes need -ExecutionPolicy Bypass to dot-source this file.
#
# PITFALLS this file already handles (keep them in mind if you write your own client):
#  - "fl", "ft", "gc", "ls"... are built-in aliases and beat functions. Don't name helpers after them.
#  - a lone "" argument is falsy: test $null, not truthiness, or empty strings silently vanish
#    and the call fails with DISP_E_PARAMNOTOPTIONAL.
#  - values from a pipeline ($_) are PSObject-wrapped -> DISP_E_TYPEMISMATCH. unwrap BaseObject.
#  - calling a VB Sub returns $null which PowerShell ADDS to a function's output; inside your own
#    functions pipe such calls to Out-Null or your return value turns into an array.
#  - Process.MainWindowHandle of a VB exe is the hidden ThunderRT6Main window (0x0 rect). ask the
#    driver for the form hwnd instead. FindWindow by caption was unreliable too.
#  - every separate powershell.exe starts clean: Add-Type types do not persist between tool calls,
#    which is why everything lives in this one dot-sourced file.

$script:AppRotName = "vbai.AppHost"
$script:AppExe = Join-Path $PSScriptRoot "template\AppHost.exe"
$script:AppObj = $null

function Set-AppTarget([string]$Exe, [string]$RotName) {
    if ($Exe) { $script:AppExe = (Resolve-Path $Exe).Path }
    if ($RotName) { $script:AppRotName = $RotName }
    $script:AppObj = $null
}

if (-not ("VbRot" -as [type])) {
Add-Type -TypeDefinition @"
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
public static class VbRot {
    [DllImport("ole32.dll")] static extern int GetRunningObjectTable(int r, out IRunningObjectTable rot);
    [DllImport("ole32.dll")] static extern int CreateBindCtx(int r, out IBindCtx ctx);
    public static List<string> Names() {
        var res = new List<string>(); IRunningObjectTable rot; IEnumMoniker em; IBindCtx ctx;
        GetRunningObjectTable(0, out rot); rot.EnumRunning(out em); CreateBindCtx(0, out ctx);
        var m = new IMoniker[1];
        while (em.Next(1, m, IntPtr.Zero) == 0) { string n; m[0].GetDisplayName(ctx, null, out n); res.Add(n); }
        return res;
    }
    // first ROT entry whose display name contains the text (file monikers may get a path prefix)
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

if (-not ("VbWin" -as [type])) {
Add-Type -ReferencedAssemblies System.Drawing @"
using System;using System.Text;using System.Drawing;using System.Runtime.InteropServices;
public static class VbWin{
    public delegate bool EP(IntPtr h,IntPtr l);
    [DllImport("user32")]static extern bool EnumWindows(EP f,IntPtr l);
    [DllImport("user32")]static extern int GetWindowThreadProcessId(IntPtr h,out int pid);
    [DllImport("user32",CharSet=CharSet.Auto)]static extern int GetWindowText(IntPtr h,StringBuilder s,int n);
    [DllImport("user32")]static extern bool PrintWindow(IntPtr h,IntPtr dc,uint f);
    [DllImport("user32")]static extern bool GetWindowRect(IntPtr h,out RECT r);
    public struct RECT{public int L,T,R,B;}
    public static string Titles(int pid){var sb=new StringBuilder();EnumWindows((h,l)=>{int p;GetWindowThreadProcessId(h,out p);
        if(p==pid){var t=new StringBuilder(512);GetWindowText(h,t,512);if(t.Length>0)sb.AppendLine(t.ToString());}return true;},IntPtr.Zero);return sb.ToString();}
    public static void Shot(IntPtr h,string p){RECT r;GetWindowRect(h,out r);var b=new Bitmap(r.R-r.L,r.B-r.T);
        using(var g=Graphics.FromImage(b)){var dc=g.GetHdc();PrintWindow(h,dc,2);g.ReleaseHdc(dc);}b.Save(p);}
}
"@
}

function Get-AppProcess { Get-Process ([IO.Path]::GetFileNameWithoutExtension($script:AppExe)) -ErrorAction SilentlyContinue }

# all top level window titles of the app. a modal MsgBox shows up as an extra window titled App.Title
# (same title as the hidden ThunderRT6Main, so compare the COUNT against a baseline)
function Get-AppTitles { Get-AppProcess | % { [VbWin]::Titles($_.Id) } }

function Connect-App {
    $script:AppObj = [VbRot]::Get($script:AppRotName)
    if (-not $script:AppObj) { throw "$script:AppRotName not found in ROT. caption says: $((Get-AppTitles) -split "`n" | select -first 1)" }
    drv Ping
}

function Start-App([switch]$Fresh, [int]$TimeoutMs = 10000) {
    if ($Fresh) { Stop-App }
    if (-not [VbRot]::Get($script:AppRotName)) {
        Start-Process $script:AppExe | Out-Null
        $t = [Diagnostics.Stopwatch]::StartNew()
        while (-not [VbRot]::Get($script:AppRotName)) {
            if ($t.ElapsedMilliseconds -gt $TimeoutMs) {
                throw "app did not register in ROT. window titles:`n$(Get-AppTitles)"
            }
            Start-Sleep -Milliseconds 100
        }
    }
    Connect-App
}

function Stop-App {
    try { if ($script:AppObj) { drv Quit | Out-Null } } catch {}
    $script:AppObj = $null
    Start-Sleep -Milliseconds 300
    $p = Get-AppProcess
    if ($p) { $p | Stop-Process -Force; $p | Wait-Process -Timeout 5 -ErrorAction SilentlyContinue }
}

# drv <Method> [args...]  - late bound IDispatch call on the registered driver object
function drv {
    param([Parameter(Mandatory)][string]$Method, [Parameter(ValueFromRemainingArguments)]$Rest)
    if (-not $script:AppObj) { Connect-App | Out-Null }
    $a = @()
    if ($null -ne $Rest) {
        $a = @($Rest | % { if ($_ -is [psobject]) { $_.psobject.BaseObject } else { $_ } })
    }
    [System.__ComObject].InvokeMember($Method, [Reflection.BindingFlags]::InvokeMethod, $null, $script:AppObj, $a)
}

# png of the form via PrintWindow. needs a FormHwnd method on the driver
function Save-AppShot([string]$Path = (Join-Path $PSScriptRoot "shot.png")) {
    $h = [IntPtr][int](drv FormHwnd)
    [VbWin]::Shot($h, $Path); $Path
}
