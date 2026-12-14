# VB6 + AI dev — START HERE

You are an AI coding agent asked to build/modify/debug **Visual Basic 6** code on a Windows box that
has the VB6 IDE installed. VB6 is old and has sharp edges that waste hours if you don't know them.
This bundle is the distilled playbook. **Read this whole file first**, then keep
`VB6_compile_and_test_notes.md` open as the deep reference.

Compiler path (standard install): `C:\Program Files (x86)\Microsoft Visual Studio\VB98\VB6.EXE`

---

## The 6 rules that will save you hours

1. **Every source file MUST be CRLF + ANSI (Windows-1252), no BOM.** If you write a `.bas`/`.cls`/
   `.frm`/`.vbp` with LF line endings (most non-Windows tooling does), VB6 rejects it with the
   useless error **`'X' could not be loaded`**. This is the #1 time-sink. Normalize *every* file you
   write, *before* compiling (`tools/vbmake.ps1` does it automatically). See `gotchas/crlf-ansi-encoding.md`.

2. **Compile from the command line with a log file:**
   ```
   VB6.EXE /make "proj.vbp" /out "err.txt" /outdir "somedir"
   ```
   Empty/`succeeded` log = OK; anything else = failure. **Always** use `/out` — errors can otherwise
   pop a modal dialog and hang. Better: use `tools/vbmake.ps1`, which parses the log and prints the
   offending **source line** with a `>>` marker (VB's line numbers are offset — the tool fixes that).

3. **OCX/ActiveX projects need an ELEVATED shell.** Anything referencing `mscomctl`, custom OCXs,
   etc. throws **`Error accessing the system registry`** unless VB6 runs elevated. Pure-code projects
   (referencing only `stdole2.tlb`) compile fine non-elevated — use those for fast logic harnesses.
   On Vista and later, VB6.EXE should also be set to **Windows XP (SP3) compatibility mode**
   (Properties → Compatibility) so the IDE gets the registry access it expects. Once that is set,
   launching VB6.EXE from a non-elevated shell fails with "requires elevation" — the fix is the
   elevated shell, not removing the compat mode. See notes §5.

4. **VB6 EXEs have no console.** `Debug.Print` goes nowhere when compiled. To test headlessly: do the
   work in `Sub Main` (or `Form_Load`), **write results to a file**, then `End`. Read the file back.
   See `templates/`.

5. **Errors lie about location — but predictably.** VB's reported "Line N" is offset from the physical
   line by the header; the map is: start at the first `Option` line, step forward N
   lines skipping hidden `Attribute` lines (`vbmake.ps1` applies it). The *file* is usually right. Wild misattribution (blaming a `Dim` far
   away) usually means a real error in a *referenced* module + lazy class compilation — bisect.

6. **Debug with copious, toggleable logging first; reach for line numbers last.** A `Public gLog As
   Boolean` gating a `L msg` file-logger localizes ~95% of bugs by proc name + values. Only instrument
   one proc with line numbers + `Erl` after logging has cornered it. You do **not** need MZTools or any
   add-in for this.

---

## Known landmines (read `gotchas/`)

- `gotchas/crlf-ansi-encoding.md` — the "could not be loaded" trap (rule 1).
- `gotchas/dim-as-new-in-loop.md` — `Dim x As New CFoo` auto-instancing bites, especially in loops.
- `gotchas/class-public-member-is-a-property.md` — a class `Public` field is secretly a `Property
  Get/Let`, so `VarPtr`/`CopyMemory`/`ByRef`-to-API against it corrupts memory. Brutal to debug.
- `gotchas/language-traps.md` — **read this before writing VB6 logic**: `IIf` evaluates both sides,
  `And`/`Or` never short circuit and are bitwise, an error in an `If` condition under `On Error
  Resume Next` runs the True branch, `Dim a, b As Long`, Integer overflow, banker's rounding,
  `Foo (x)` passes ByVal, and more. All verified by `gotchas/language_traps_harness/`.
- `gotchas/declare-and-c-dll-traps.md` — **read before writing any `Declare` for your own C DLL**:
  `BOOL` is not `Boolean`, C `int` is `Long`, Declare Strings are converted to ANSI (`Len` not
  `LenB` for buffers), return `SysAllocStringByteLen` not `SysAllocString`, `pack(4)` structs,
  error 48/53/453 meanings.
- `gotchas/mid-per-char-is-slow.md` — scanning a string with `Mid$(s,i,1)` per char allocates a BSTR
  each call; index a byte array instead. (Manual `Mid$` parse benchmarked *slower* than ScriptControl.)
- **Adding ROT access to an app for AI driving?** Read `ui_driving/ROT_HOST_NOTES.md` first.
  `makeAllPublic` flags **every** class in the host public, so `TypeName()` returns `"Object"` for
  all of them (even existing instances) and `TypeName`-based checks fail silently. Use `TypeOf x Is
  CFoo`, create the driver *after* the patch, and gate it behind an automation switch.
- **Shipping an app with ActiveX DLLs/OCXs?** Start from `Sub Main` and let the exe register its own
  dependencies from `App.Path` before any form loads: `self_register_startup.md` +
  `templates/modSelfReg.bas` (in-process `DllRegisterServer`, UAC `regsvr32` fallback, `/check` switch).
- **Before writing boilerplate** (command-line parsing, running a console program and capturing its
  output, file/folder helpers, file dialogs without an OCX, elevation checks), use `code_lib/`. It's
  tested, and its `README.md` lists the traps found while testing it (e.g. `CCmdOutput2.cls` is
  class `CCmdOutput`).

---

## The workflow that actually works

1. Write/edit source → **normalize CRLF+ANSI** (rule 1).
2. Quick sanity: proc `Sub/Function/Property` openers == `End` closers; form control names have handlers.
3. **Pure logic:** build a minimal `Sub Main` harness (`templates/`) referencing only the files under
   test + `stdole2` → `/make` (or `vbmake.ps1`) → run the EXE → read its output file.
4. **OCX / full app:** run the shell **elevated**, then `/make` (or `vbmake.ps1`) the real `.vbp`.
5. Error at a nonsense line → map it with `vbmake.ps1`; still unclear → **bisect** (stub the suspect
   class/module, add back until it breaks). Suspect encoding first.
6. Native DLLs: check PE bitness (VB6 = x86) and P/Invoke-smoke-test under **matching-bitness**
   PowerShell before trusting them. `Declare` is stdcall-only. **Writing the C side yourself?**
   Follow `C_DLL_integration.md` (build, exports, string/array/struct passing, leak checks).
7. Can't run VB6 at all? Mirror the logic in Python/another lang against real data to prove the
   algorithm, then let the compile catch syntax.

---

## What's in this bundle

```
README.md                        <- you are here
VB6_compile_and_test_notes.md    <- the full deep reference (everything, with PowerShell snippets)
self_register_startup.md         <- Sub Main startup that registers the app's own DLLs/OCXs (sandsprite trick)
C_DLL_integration.md             <- VB6 + your own C DLL: build x86/stdcall/exports, Declare type
                                    mapping, strings/Variants/arrays/UDTs/callbacks, error numbers,
                                    API design patterns from duk4vb/py4vb/yara/dynproxy
c_dll_harness/                   <- C DLL + VB6 console harness proving each rule (run_all.ps1)
gotchas/                         <- standalone landmine write-ups (+ language_traps_harness/ proof)
paper/                           <- the human-facing intro paper for this pack (sandsprite.com)
tools/vbmake.ps1                 <- compile wrapper: maps VB line -> physical line, prints source
templates/                       <- copy-paste working scaffolding:
    minimal_submain.vbp + modTest.bas   (headless logic harness)
    minimal_form.vbp   + frmTest.frm    (form / WithEvents harness; Form_Load + End)
    modSelfReg.bas                      (Sub Main self-registering startup; edit its CONFIG block)
code_lib/                        <- drop-in boilerplate, all stdole2-only, tested (harness/: 19/19 pass):
    CCmdLine / CCmdOutput2 / CFileSystem2 / clsCmnDlg / ModElevate / modRunAsTI(+Poll)
    README.md                           usage + the traps found while testing
examples/                        <- real, working reference code (a SQLite data layer):
    modSqlUtil / CSqlite / CSqliteStmt  (+ README)
ui_driving/                      <- drive a LIVE VB6 GUI from PowerShell over the ROT:
    ROT_HOST_NOTES.md                   what ROT access changes host-wide (TypeName -> "Object", order,
                                        error 98) + host modification checklist; proof in rot_typename_harness/
    DRIVE_UI_DEBUGGING.md               field notes: architecture, ROT gotchas, driver rules,
                                        modal-dialog handling, timing, A/B + profiling patterns
    CRemotelyScriptable.cls             ROT registration + private->public class patch
    rot_client.ps1                      Start-App / drv <Method> / Get-AppTitles / Save-AppShot
    template/                           minimal compiling ROT host (form + CDriver + helpers)
    example_filterList/                 full real harness (timing probe, A/B diff, PASS/FAIL)
```

**Need to test UI behavior or timing, not just logic?** Read `ui_driving/DRIVE_UI_DEBUGGING.md`.
Short version: host the thing in a form, register a `CDriver` object in the ROT (call
`makeAllPublic` *before* creating it), send real `WM_CHAR`/`WM_KEYDOWN` messages, give the
component a `Busy` flag and an `Automation` flag (no modal MsgBox), time with QPC inside the app.

**Portability note:** paths inside the templates/examples are placeholders or were from the authoring
machine — adjust absolute paths to wherever you drop this. The `.bas`/`.cls`/`.frm` files themselves
are path-free (except `vbmake.ps1`, which uses the standard VB6.EXE install path above). The
`examples/` need the wqweto/vbsqlite runtime (`debug_sqlite3.dll` + `mdSqlite.bas` +
`mdSqliteHelper.bas`) to actually compile — they're here as *patterns*, not a drop-in build.

Golden rule: when in doubt, it's the line endings.
