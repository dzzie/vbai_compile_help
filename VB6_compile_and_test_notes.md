# Compiling & Testing VB6 from the Command Line (with the VB6 IDE installed)

A practical field guide for building/verifying VB6 code non-interactively (scripts, agents,
CI-ish loops) on a modern Windows box that has Visual Studio 6 installed. Everything here was
learned the hard way — the error catalog near the bottom is the payoff.

Compiler: `C:\Program Files (x86)\Microsoft Visual Studio\VB98\VB6.EXE`

---

## 1. The core command

```
VB6.EXE /make "<project>.vbp" /outdir "<dir>" /out "<errlog>.txt"
```

- `/make` builds the EXE/DLL/OCX defined by the project's `Type=`.
- `/outdir` overrides where the binary lands (handy so you don't clobber the real build).
- `/out <file>` redirects compile errors to a text file (empty/absent = success). **Always use it** —
  otherwise errors can pop a modal dialog and hang a non-interactive run.
- Exit code is unreliable; check for the output binary AND read the `/out` log.
- `/d NAME=val[:NAME2=val]` sets conditional-compilation constants for the build (overrides the
  project's own). Handy for `#If DEBUGLOG Then` blocks: `/d DEBUGLOG=1` for a chasing build, omit
  for release. `vbmake.ps1 -Define "DEBUGLOG=1"` passes it through.

Success log looks like: `Build of 'x.exe' succeeded.`
Anything else (even one terse line) means it failed.

PowerShell invocation that works headless:

```powershell
$vb  = "C:\Program Files (x86)\Microsoft Visual Studio\VB98\VB6.EXE"
$dir = "C:\path\to\proj"
& $vb /make "$dir\proj.vbp" /out "$dir\err.txt" /outdir $dir | Out-Null
"built=$(Test-Path "$dir\proj.exe")  log=$((Get-Content "$dir\err.txt" -ErrorAction SilentlyContinue) -join ' | ')"
```

---

## 2. THE #1 GOTCHA: line endings & encoding

VB6 source files (`.bas`, `.cls`, `.frm`, `.vbp`) **must be CRLF and ANSI (Windows-1252), no BOM.**
Any tool that writes LF-only (most editors/agents on non-Windows defaults) produces files VB6 rejects
with the maddeningly generic:

```
'C:\...\Something.cls' could not be loaded
```

That error is almost ALWAYS line endings, not code. Normalize before compiling:

```powershell
# decode: UTF-8 if it has a BOM or is valid UTF-8, else treat as 1252 (don't mangle existing ANSI)
$b = [IO.File]::ReadAllBytes($f)
$u8 = New-Object Text.UTF8Encoding($false, $true)   # throws on invalid UTF-8
try   { $t = $u8.GetString($b); if ($t.Length -and $t[0] -eq [char]0xFEFF) { $t = $t.Substring(1) } }
catch { $t = [Text.Encoding]::GetEncoding(1252).GetString($b) }
$t = $t -replace "`r`n","`n" -replace "`n","`r`n"                          # any -> CRLF
[IO.File]::WriteAllText($f, $t, [Text.Encoding]::GetEncoding(1252))        # ANSI, no BOM
```

Note: plain `ReadAllText($f)` decodes as UTF-8 and will silently turn existing ANSI accented
characters into `?`. Use the version above, or just run `tools\vbmake.ps1`, which does it for you.

Do this to every file you generate/edit before every compile. When the VB6 IDE saves a file it
rewrites it in canonical CRLF/ANSI, so files touched by the IDE are already fine — but files you
edit externally are not.

Quick check:

```powershell
$b=[IO.File]::ReadAllBytes($f); "CR=$(($b|?{$_ -eq 13}).Count) LF=$(($b|?{$_ -eq 10}).Count)"  # equal = CRLF
```

---

## 3. Minimal, WORKING .vbp templates

VB6 `/make` needs the standard boilerplate keys or it fails startup resolution. A too-minimal vbp
throws "Must have startup form or Sub Main()". Use these.

### Console-less EXE with `Sub Main` (best for headless logic tests)

```
Type=Exe
Reference=*\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\Windows\SysWOW64\stdole2.tlb#OLE Automation
Module=modTest; C:\abs\path\modTest.bas
Class=CFoo; C:\abs\path\CFoo.cls
Startup="Sub Main"
ExeName32="test.exe"
Command32=""
Name="test"
HelpContextID="0"
MajorVer=1
MinorVer=0
RevisionVer=0
AutoIncrementVer=0
ServerSupportFiles=0
CompilationType=0
OptimizationType=0
FavorPentiumPro(tm)=0
CodeViewDebugInfo=0
NoAliasing=0
BoundsCheck=0
OverflowCheck=0
FlPointCheck=0
FDIVCheck=0
UnroundedFP=0
StartMode=0
Unattended=0
Retained=0
ThreadPerObject=0
MaxNumberOfThreads=1
```

Notes:
- `Startup="Sub Main"` (literal). The `Sub Main` must be `Public` in a `.bas` module.
- File paths can be absolute (cross-directory) or relative to the vbp; absolute is easiest for scratch harnesses.
- `Module=Name; path`, `Class=Name; path`, `Form=path`. The `Name` must equal the file's `Attribute VB_Name`.
- The `stdole2.tlb` reference by GUID resolves from the registry regardless of the path you write.

### Form-startup EXE (needed to test forms / WithEvents / control code)

Same header but:
```
Form=C:\abs\path\frmTest.frm
Startup="frmTest"
```

---

## 4. Headless test harness pattern

`Debug.Print` goes nowhere in a compiled EXE, so a test must emit its result somewhere you can read.
Two ways — **console output is preferred** (a human can just rerun the exe and see it; automation
captures stdout), with a **log file** as the fallback when you can't make the exe a console app.
Wrap everything in error handling so nothing blocks.

### Console output — preferred (visible, rerunnable)

A VB6 EXE *can* write to stdout — call `WriteFile` on `GetStdHandle(STD_OUTPUT_HANDLE)`. The one
requirement is that the EXE be built with the **CONSOLE subsystem** so it attaches to the console
(or the captured pipe). Two ways to get that:

- add a `[VBCompiler]` section with `LinkSwitches=/SUBSYSTEM:CONSOLE` to the `.vbp` (VB6 hands it to
  LINK), **or**
- flip the subsystem post-compile — the PE optional header `Subsystem` WORD (at optional-header
  offset 68): `2` = GUI → `3` = console. (One-byte patch; handy when you're already post-processing
  the exe.)

Then print with this helper — no dependency beyond `kernel32`, so it also works in fused/standalone
builds:

```vb
Private Declare Function GetStdHandle Lib "kernel32" (ByVal nStdHandle As Long) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As Long, _
    lpBuffer As Any, ByVal nBytes As Long, lpWritten As Long, ByVal lpOverlapped As Long) As Long

Private Sub outln(ByVal s As String)
    Dim b() As Byte, w As Long
    s = s & vbCrLf
    b = StrConv(s, vbFromUnicode)                             ' ANSI bytes
    WriteFile GetStdHandle(-11&), b(0), UBound(b) + 1, w, 0&  ' -11 = STD_OUTPUT_HANDLE
End Sub

Public Sub Main()
    On Error GoTo EH
    ' ... exercise code ...
    outln "RESULT=OK  count=" & n
    Exit Sub
EH:
    outln "RESULT=FAIL  " & Err.Number & ": " & Err.Description
End Sub
```

Run it — a human sees the output directly; automation captures and asserts on it:

```powershell
& "$dir\test.exe"                        # human: just see the result
$out = (& "$dir\test.exe" | Out-String)  # automation: capture + check
if ($out -notmatch 'RESULT=OK') { throw "test failed: $out" }
```

(wqweto's `CreateObject("Scripting.FileSystemObject").GetStandardStream(1).Write` works too and
needs the same CONSOLE subsystem, but it pulls in OLE/FSO; the `kernel32` helper above has no such
dependency.)

### Log-file style (fallback — no console subsystem needed)

```vb
Attribute VB_Name = "modTest"
Option Explicit
Public Sub Main()
    Dim out As String
    On Error GoTo EH
    ' ... exercise code, append to out ...
    out = out & "RESULT=OK" & vbCrLf
    GoTo done
EH:
    out = out & "ERROR " & Err.Number & ": " & Err.Description & vbCrLf & "RESULT=FAIL" & vbCrLf
done:
    Dim f As Integer: f = FreeFile
    Open Environ$("TEMP") & "\test_out.txt" For Output As f
    Print #f, out
    Close f
End Sub
```

Run it and read the file:
```powershell
& "$dir\test.exe" | Out-Null
Get-Content "$env:TEMP\test_out.txt"
```

### Form style (do work in `Form_Load`, then `End` so no window shows)

Put the logic in `Private Sub Form_Load()`, finish with `End`. The form never becomes visible
because `End` fires before the message loop. This is the ONLY way to test form-hosted things like
`Private WithEvents x As CSomething` (see §7).

---

## 5. The elevation / registry wall (OCX projects)

Two related walls hit projects that reference OCX/ActiveX (mscomctl, scivb2, msscript, custom OCXs):

- **`Error accessing the system registry`** — command-line VB6 can't read the referenced components'
  typelib registry keys without an elevated token. Pure-code projects that reference only
  `stdole2.tlb` compile fine non-elevated; the moment you add an OCX reference, this appears.
  **Fix: run the compile elevated (the IDE "Run as administrator" is the normal path).**

- **`Program 'VB6.EXE' failed to run: The requested operation requires elevation`** — appears when
  VB6.EXE has an AppCompat layer forcing elevation (e.g. after you've launched it "as admin" and
  Windows tagged it). A non-elevated caller then can't launch it at all. Check:

  ```powershell
  Get-ItemProperty "HKCU:\Software\Microsoft\Windows NT\CurrentVersion\AppCompatFlags\Layers" |
    Select-Object -Property * | Out-String | Select-String VB6
  ```
  A value like `~ RUNASADMIN` (or a compat mode) on the VB6 path is the cause.

**Recommended VB6 setup on Vista / 7 / 10 / 11: Windows XP compatibility mode.** The VB6 IDE was
written for XP-era registry access. Set VB6.EXE to *Run this program in compatibility mode for:
Windows XP (Service Pack 3)* (right click VB6.EXE → Properties → Compatibility). Without it the IDE
hits registry errors on newer Windows (control and reference registration, typelib lookups). The
setting is stored as an AppCompat layer:

```
HKCU\Software\Microsoft\Windows NT\CurrentVersion\AppCompatFlags\Layers
  C:\Program Files (x86)\Microsoft Visual Studio\VB98\VB6.EXE = "~ WINXPSP3"
```

On the authoring machine that `~ WINXPSP3` layer (no explicit `RUNASADMIN`) is what made a
non-elevated launch fail with "requires elevation". So with the recommended setup, plan on running
the agent's shell elevated for every compile, including pure-code harnesses.

**OCX references in the .vbp** look like `Object={GUID}#2.0#0; MSCOMCTL.OCX`. The OCX must be
registered (32-bit: `C:\Windows\SysWOW64\regsvr32.exe x.ocx`, elevated) and its registered typelib
version should match the `#major.minor` in that line; a missing or mismatched registration shows up
as the control failing to load when the form is opened, not as a clean compile error.

**Resolution (confirmed):** run the whole shell (or agent session) **elevated** and command-line
`/make` compiles the full OCX-referencing project clean — no registry error, and the "requires
elevation" launch block is moot (elevated launching elevated is fine). That's the simplest fix.

**Can you self-elevate from a non-elevated script? No.** `schtasks /create ... /RL HIGHEST` itself
needs elevation ("Access is denied"), and `at.exe` is gone on Win10+. `runas` can't take a password
on stdin. So the options are, in order:
1. Launch the shell/session elevated (everything it runs is then elevated — fine on your own box).
2. **Least privilege:** from an elevated prompt *once*, create a scheduled task that runs the compile
   with `/RL HIGHEST`; thereafter a non-elevated caller can `schtasks /run /tn <name>` (running an
   existing task doesn't re-prompt) and poll a done-file. Keeps the session unprivileged, elevates
   only the compile.
3. Pure-code harnesses (only `stdole2`) compile non-elevated regardless — no OCX typelib to read.

**The end user's side of the same wall** is the shipped app finding its ActiveX DLLs/OCXs unregistered.
Solve that in the app itself: start from `Sub Main` and register the copies in `App.Path` before any form
loads. See `self_register_startup.md` and `templates/modSelfReg.bas`.

Tried and failed: setting `__COMPAT_LAYER=RunAsInvoker` before launching VB6.EXE did **not** get
past "requires elevation" on the authoring machine. Do not burn time on it; use the options above.

Check the launch-elevation flag with:
```powershell
Get-ItemProperty "HKCU:\Software\Microsoft\Windows NT\CurrentVersion\AppCompatFlags\Layers" |
  Select-Object -Property * | Out-String | Select-String VB6
```

---

## 6. Reading compile errors (they LIE about location)

VB6 `/make` frequently reports the wrong file/line:

- It anchors errors to the nearest declaration / the `Sub` line / the startup module, not the real spot.
- It compiles classes **lazily** — an unreferenced class may "build fine", then the same class throws
  once something references it (so a green build doesn't prove every class compiled).
- A genuine error inside class `A` can surface as a "Syntax error" on an innocuous `Dim`/`Public`/`Sub`
  line in module `B` that merely references `A`.

**Method: bisect.** When a "Syntax error" points at obviously-valid code:
1. Reduce the referenced class/module to a stub (header + one trivial member) and rebuild.
2. If it now builds, add members back a chunk at a time until it breaks — that's the culprit region.
3. Swap suspect types for known-good ones to isolate whether it's the type or the surrounding code.

Real syntax traps that actually cause these:
- Single-line proc definitions with colons: `Public Sub X(): ... : End Sub` — expand to multi-line.
- Line-ending/encoding issues (see §2) masquerading as syntax errors.

**Perspective:** the *wild* misattribution (blaming a `Dim` five procs away) was almost entirely a
**synthetic-harness** artifact — cross-module type resolution + lazy class compilation in hand-built
scratch vbps. In a **normal, well-formed project** the reported **file is right** and the line is only
*offset*, not random (see mapping below).

### Mapping VB's reported line to the physical line (EXACT — calibrated)

VB's `Line N` in the log is **not** the physical file line; it counts code lines after the hidden
header. Calibrated across all three module types:

```
physical_line = (physical line of the first `Option` statement) + N
```

Keying off the first `Option ` line skips the `.cls`/`.frm` `BEGIN..END` design block. **But** VB
also hides procedure-level `Attribute x.VB_*` lines that sit *after* `Option` (`VB_VarHelpID = -1`
after a `WithEvents` decl, `VB_UserMemId` in a default property, `VB_Description`, ...). Those don't
count toward N, so the true rule is: start at the `Option` line and step forward N lines, **skipping
any `Attribute` line** on the way. `vbmake.ps1` does this. Verified (no hidden attributes present): a `.bas` error on physical 6, `.cls` on 18, `.frm` on 21 all
reported `Line 4`; their first-`Option` lines were 2 / 14 / 17 (2+4=6, 14+4=18, 17+4=21).

### `vbmake.ps1` — the wrapper that does all this

`tools\vbmake.ps1` normalizes every source file in the .vbp to CRLF/ANSI, runs `/make`, parses the log, applies the mapping above,
and prints the offending source line with a `>>` marker + context. Run from an elevated shell:

```
powershell -ExecutionPolicy Bypass -File vbmake.ps1 <project.vbp> [outdir]
```

Note the log regex must tolerate the comma VB emits: `in File 'PATH', Line N : message`
(pattern used: `in File '([^']+)',?\s*(?:Line\s*(\d+))?\s*:\s*(.+)`).

---

## 7. WithEvents can't be tested from a `.bas`

A `.bas` module can't host `WithEvents`, and (in command-line `/make` harnesses) referencing an
event-exposing class from a `.bas` can misbehave. The consumer of an event class is normally a
Form/Class module. **To test a class with `Public Event ...`, host it in a Form** with
`Private WithEvents obj As TheClass` and drive it from `Form_Load`. The hand-written
`Attribute obj.VB_VarHelpID = -1` line is optional — the IDE re-adds it on save; omit it if hand-writing.

---

## 8. Verifying native DLLs (e.g. sqlite) without VB

Before wiring a native DLL into VB, confirm bitness and that it loads/exports what you expect.

### PE machine type (32 vs 64 bit)

```powershell
$b=[IO.File]::ReadAllBytes($dll); $pe=[BitConverter]::ToInt32($b,60)
$m=[BitConverter]::ToUInt16($b,$pe+4)
"Machine=0x{0:X4} ({1})" -f $m, $(if($m -eq 0x14c){"x86"}elseif($m -eq 0x8664){"x64"}else{"?"})
```
VB6 needs **x86 (0x014C)**.

### Call it via P/Invoke — but match bitness!

A 32-bit DLL fails in 64-bit PowerShell with `BadImageFormatException` / "incorrect format".
Run the P/Invoke under 32-bit PowerShell:

```
C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe -NoProfile -File test.ps1
```

`Add-Type` a `[DllImport(dll, CallingConvention=StdCall)]` and call a simple export (e.g.
`sqlite3_libversion`) to prove the DLL is functional and the calling convention is right — all
independent of VB6.

### stdcall vs cdecl

VB6 `Declare` is **stdcall only**. The official sqlite `sqlite3.dll` is **cdecl** — VB6 can't
`Declare` it directly; you need a stdcall build, or a cdecl bridge (DispCallFunc, or the
`.cobj`/custom-linker trick used by Krool's VBSQLite / wqweto's vbsqlite). A plain-`Declare`
stdcall DLL (e.g. wqweto's `debug_sqlite3.dll`) needs no COM registration — just sit it next to the
EXE. For IDE debugging, `LoadLibrary` it in `Form_Load` (and free in `Unload`) so it resolves.

**Building the C side yourself** (exports, `.def` vs `#pragma`, CRT-free builds when the Windows SDK
is missing, and every data passing rule): see `C_DLL_integration.md` and `c_dll_harness/`.

---

## 9. Cross-checking logic without VB at all

When you can't run VB6 (elevation wall) but need to validate SQL / parsing / algorithms, mirror the
logic in Python (or any scripting lang) against the same real data. It won't prove the VB compiles,
but it verifies the *algorithm/SQL semantics* is correct, so the remaining risk is just VB syntax —
which the IDE compile catches instantly. This session verified the whole SQLite schema, the
parsers, and every filter/export query in Python first, then only had to fix VB typos.

---

## 10. Fast sanity checks (before every compile)

```powershell
# proc balance: openers should equal closers
$subs=(Select-String $f -Pattern '^(Private |Public |Friend )?(Sub|Function|Property) ').Count
$ends=(Select-String $f -Pattern '^End (Sub|Function|Property)').Count
"$subs / $ends"   # unequal = missing End / stray proc

# every command button on a form has its handler
Select-String $f -Pattern 'CommandButton (\w+)'      # controls
Select-String $f -Pattern 'Sub (\w+)_Click'          # handlers
```

Also: TabIndex values in a `.frm` must be unique; new controls should take the next free integers.

---

## 11. Editing `.frm` files by hand

- The form-definition block (`Begin VB.Form ... End`) is whitespace/format-sensitive. The IDE writes
  canonical form (trailing space after `Begin VB.X name `, fixed indentation). After the IDE saves a
  form, match its exact text when patching, and re-normalize CRLF after your edit.
- To add a control: insert a `Begin VB.CommandButton name ... End` block inside the form block with a
  unique `TabIndex`, and add the matching `Private Sub name_Click()` in the code section. Wiring is by
  control **name**, not position — rough coordinates are fine; drag in the designer later.
- If you edit a `.frm`/`.bas`/`.cls` on disk while the project is open in the IDE, the IDE won't see it
  until you let it reload (it may prompt "file changed, reload?" — say yes; if not prompted, close the
  project without saving and reopen).

---

## 12. Workflow summary that actually works

1. Generate/edit source → **normalize CRLF/ANSI** (§2).
2. Sanity check proc balance / control-handler pairing (§10).
3. For **pure-code** logic: build a `Sub Main` or Form harness with a **minimal vbp** referencing only
   the files under test + `stdole2` → `/make` non-elevated → run → read the output file (§3–4).
4. For anything referencing **OCXs / the full app**: run the shell **elevated**, then command-line
   `/make` (or `vbmake.ps1`) compiles it clean (§5). Non-elevated hits the registry wall.
5. When errors point at nonsense lines: map the line (§6, `vbmake.ps1`), then bisect if still unclear.
   Suspect encoding first.
6. For native DLLs: verify bitness + P/Invoke under matching-bitness PowerShell before trusting them (§8).
7. When VB can't run, mirror the logic elsewhere to de-risk, then let the compile catch syntax (§9).

---

## 13. Runtime debugging: logging first, line numbers last (covers ~95%)

The pragmatic order of attack — you rarely need exact line numbers:

- **Copious logging, gated by a module/global flag.** A `Public gLog As Boolean` gates a `L msg`
  helper. Sprinkle it liberally (proc entry/exit, before/after risky calls, key values). Flip it off
  for release — near-zero cost when off, and you can turn it on to chase one bug without a rebuild if
  the flag is settable.
- Only once logging has **cornered the failure to one proc** do you instrument *that* proc — add a few
  line numbers + `Erl`, or just finer logging. `Erl` returns 0 unless a numbered line precedes the
  error, so numbering is opt-in per proc, never project-wide.
- **No add-in required.** MZTools/CodeSMART only bulk-insert the `10 20 30…` labels; you can hand-add a
  handful to one proc, or skip line numbers entirely and rely on **proc-name-in-handler**
  (`On Error GoTo EH` → log `Err.Number` + `Err.Description` + a proc-name string constant). "Which
  proc + the error text" localizes most bugs.
- Make error *codes* legible at the source: map library result codes to names (e.g. SQLite
  `SQLITE_CONSTRAINT (19)` instead of a bare `19` — the `SQLITE_*` constants already live in the
  binding module). A raw `vbObjectError + rc` tells you nothing; the name does.

Minimal toggleable logger:
```vb
' in a .bas
Public gLog As Boolean
Public Sub L(ByVal s As String)
    If Not gLog Then Exit Sub
    Dim f As Integer: f = FreeFile
    Open App.Path & "\debug.log" For Append As f
    Print #f, Format$(Now, "hh:nn:ss") & "  " & s
    Close f
End Sub
```
`L "CFoo.OpenDb path=" & dbPath`, set `gLog = True` while chasing, off otherwise.

---

## 14. Differential & comparison testing

Beyond "does it compile / does it run," two techniques earn their keep when correctness or a rewrite
decision is on the line — plus a note on how much rigor to spend.

**A/B differential testing (prove a rewrite is equivalent).** When you replace or rewrite logic (swap
one parser/algorithm for another), don't eyeball it — run **both** over the **same real input** and
diff the outputs:
1. Gate the two implementations behind a flag/const (or just build twice).
2. Compile each; run each over identical real data; capture each result to a store (a file, or a
   SQLite table).
3. Diff the two outputs field-by-field / row-by-row with a tiny Python/PowerShell script. **Byte-
   identical across real data = safe to swap;** any diff points straight at the divergence.

This is how you retire an old code path with confidence instead of hope.

**Head-to-head benchmark (justify the choice).** Time both implementations on the same input (`Timer`
before/after in the harness; write ms to the output file). Don't assume — the "obviously faster" one
sometimes loses (a hand-rolled scanner can be beaten by a compiled library call; see
`gotchas/mid-per-char-is-slow.md`). Numbers decide.

**Isolated class unit tests (before integration).** You *can* genuinely unit-test a single class
before wiring it into the main project: put just that `.cls` (+ its deps + `stdole2`) in a minimal
`Sub Main` vbp, call its methods with known inputs, and assert expected-vs-actual, tallying PASS/FAIL
to the output file. In isolation it compiles faster, dodges the OCX/elevation wall, and pins failures
to the class.

```vb
' assert helper for an isolated-class harness
Private nPass As Long, nFail As Long, rpt As String
Private Sub Chk(ByVal what As String, ByVal got As String, ByVal want As String)
    If got = want Then
        nPass = nPass + 1
    Else
        nFail = nFail + 1
        rpt = rpt & "FAIL " & what & " got[" & got & "] want[" & want & "]" & vbCrLf
    End If
End Sub
' Chk "opened", CStr(o.IsOpen), "True"  ...  then write nPass/nFail + rpt to a file
```

**Match rigor to criticality — it's a spectrum, not all-or-nothing.** Spend effort where the risk is:
- trivial / low-risk glue → a clean **compile** may be enough;
- ordinary logic → a **smoke harness** (run it, check the result file);
- critical / intricate / a code path you're retiring → **isolated unit tests + A/B differential +
  benchmark**.

Pick the lightest rung that makes you genuinely confident. (Honest example: the classes behind these
notes were smoke- and differential-tested rather than formally unit-tested before integration —
adequate for the stakes, but a more critical or safety-relevant component would have warranted proper
isolated unit tests first.)

---

## 15. More compile gotchas (from the ucFilterList / UI-driving session)

- **Module-level declarations after the first procedure** → `Only comments may appear after End
  Sub, End Function, or End Property`. Every module-level `Private x As ...` goes above all procs.
- **`Public Const` in a Form/Class/UserControl** → "Constants, fixed-length strings, arrays,
  user-defined types and Declare statements not allowed as Public members of object modules".
  Use `Private Const` (or move it to a `.bas`). `Private Type` is fine in object modules.
- **A local named like a Sub** (`Dim note` + `Sub Note`, VB is case-insensitive) shadows the Sub
  inside that procedure. Rename the local.
- **`CLng("&hABC&")`** — a type suffix inside a *string* raises type mismatch. And note
  `CLng("&hFFFF")` on a string is 65535, while the literal `&HFFFF` is -1 (Integer).
- **The type name is the file's `Attribute VB_Name`, not its filename.** `CCmdOutput2.cls` contains
  `VB_Name = "CCmdOutput"`, so `Dim x As CCmdOutput2` fails with "User-defined type not defined". In a
  hand-written `.vbp`, the name before `;` must also be the `VB_Name`: `Class=CCmdOutput; CCmdOutput2.cls`.
  When you add a file you didn't write, `grep VB_Name` first.
- **Library modules lifted from a demo project** often still call `Form1.Something` (e.g. a logger).
  That compiles only if your project has a `Form1` with that member. The error is "Variable not
  defined" on that line. Stub it or re-point it.
- **ucFilterList / ListView column widths are twips** (the control's ScaleMode): `"60,150"` gives
  4px and 10px columns. Multiply pixels by `Screen.TwipsPerPixelX`.
- **Conditional compile for experiments:** `#If FL_PROFILE Then` / `#If MODE = 2 Then`, built with
  `vbmake.ps1 proj.vbp outdir -Define "FL_PROFILE=1:MODE=2"`. Free in normal builds.
- **Build a consumer you must not touch:** robocopy it to a scratch dir (exit code 1 = success),
  build it unmodified first as a baseline, then swap your component in and rebuild.

For driving and timing a running GUI (ROT automation, real input, modal-dialog detection,
screenshots, A/B differential tests), see `ui_driving/DRIVE_UI_DEBUGGING.md`.

---
_Generated from a working session integrating SQLite into a VB6 app; updated after the
elevated compile loop + exact line-mapping were nailed down._
