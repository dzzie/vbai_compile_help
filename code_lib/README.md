# code_lib: drop-in VB6 boilerplate

Battle-tested helper classes and modules. Add the file to your `.vbp` and go. Every file here was
compiled with `tools/vbmake.ps1` and exercised by `harness/` (`libtest.exe`: **19 pass, 0 fail**,
output in `harness/expected_output.txt`). All of them need only `stdole2`, with no other references or OCXs.

| File | Class / module name | What it gives you |
|---|---|---|
| `CCmdLine.cls` | `CCmdLine` | Parse `/switch value -flag "quoted arg"` command lines |
| `CCmdOutput2.cls` | **`CCmdOutput`** (see warning below) | Run a console program, capture stdout/stderr + exit code, with timeout |
| `CFileSystem2.cls` | `CFileSystem2` | File/folder macros: exists, list, read, write, copy, delete, path pieces |
| `clsCmnDlg.cls` | `clsCmnDlg` | Open/Save/Color/Folder dialogs **without** `comdlg32.ocx` |
| `ModElevate.bas` | `ModElevate` | Is-admin / is-elevated checks, relaunch `runas`, env vars, UIPI message filter |
| `modRunAsTI.bas` | `modRunAsTI` | Launch a process as TrustedInstaller/SYSTEM (needs an admin to start) |
| `modRunAsTIPoll.bas` | `modRunAsTIPoll` | Same as above, plus piped stdout, polling, Ctrl+C to the child |

## Traps found while testing (read these)

1. **`CCmdOutput2.cls` declares `Attribute VB_Name = "CCmdOutput"`.** The type is `CCmdOutput`.
   In a hand-written `.vbp` use `Class=CCmdOutput; CCmdOutput2.cls`; `Dim x As CCmdOutput2` gives
   "User-defined type not defined". General rule: the name before the `;` in a `.vbp` line, and
   the name in your code, must equal the file's `VB_Name`, **not** its filename.
2. **`modRunAsTI` and `modRunAsTIPoll` call `Form1.AppendLog` from `PostLog`.** That is left over
   from their demo project. Without a `Form1` that has `Public Sub AppendLog(ByVal s As String)` the
   module fails with "Variable not defined" on `Form1.AppendLog`. Either give your main form that
   method or edit `PostLog` to call your own logger. (The harness uses a stub `Form1.frm`.)
3. **Use only one of the two RunAsTI modules.** Both define `Public Function LaunchAsTI`, so both in one
   project gives "Ambiguous name detected". `modRunAsTIPoll` also exports **public** `GetExitCodeProcess`,
   `SleepMs` and `GetTickCount` Declares, and `ModElevate` exports a public `AryIsEmpty`. If another
   module also declares any of these `Public`, you get an ambiguous-name error. Keep your own copies `Private`.
4. **`CFileSystem2.WriteFile` / `AppendFile` use `Print #`, which appends a CRLF.** `WriteFile f, "abc"`
   then `ReadFile(f)` gives `"abc" & vbCrLf` (verified). For exact bytes, use `Open ... For Binary` + `Put`.
5. **`CCmdOutput` timeout/abort kills only the direct child**, with exit code **-22**.
   `GetCommandOutput , "cmd /c ping ..."` with `maxExecSecs` kills `cmd.exe`, but `ping` keeps
   running as an orphan. Launch the real exe directly when you need the kill to stick.
6. `CCmdLine.cls` is `VB_Exposed = True`. In a Standard EXE, VB prints "can not be public in this
   type of project... changed to private". That is a harmless warning, but it shows in the `/make`
   log, so don't let it mask a real error below it.
7. `ModElevate.RunElevated` **does not wait** and gives you no exit code (it uses `ShellExecuteEx`
   without `SEE_MASK_NOCLOSEPROCESS`). To elevate a helper and wait on its result, use
   `RunElevatedWait` in `templates/modSelfReg.bas`.
8. `clsCmnDlg.OpenDialog` / `SaveDialog` use a **255-char** filename buffer (`nMaxFile = 255`), so a
   longer path can't be returned. With `pHwnd` omitted, the dialog's owner is whatever window is
   in the foreground. Pass `Me.hwnd`.

## Quick usage

```vb
' --- CCmdLine: myapp.exe /in c:\a.txt -verbose -name 'two words' loose
Dim cl As New CCmdLine          ' (fine here: one-shot, not in a loop)
cl.LoadArgs                     ' no arg = Command$; or pass a string to test
If cl.ArgExists("verbose") Then ...
inFile = cl.GetArg("in")        ' "c:\a.txt"   (keys are lowercased, single quotes act like double)
' a switch with no value stores "[empty]"; loose args are added without a key

' --- CCmdOutput: run + capture
Dim co As CCmdOutput
Set co = New CCmdOutput
co.CfgOpts True, 30             ' hide window, 30 s timeout (0 = none)
If co.GetCommandOutput(, "cmd.exe /c dir C:\") Then
    Debug.Print co.exitCode, co.result
End If
' GetCommandOutput(exePath, args): if the exe path has spaces, pass it as the 1st arg.
' Event OutPutAvailable(Data) streams output (WithEvents, host in a form/class; the child must flush).
' co.abort to cancel a running command from an event handler.

' --- CFileSystem2
Dim fso As New CFileSystem2
If Not fso.FolderExists(d) Then fso.CreateFolder d
files = fso.GetFolderFiles(d, "*.log", True, True)   ' full paths, recursive; empty folder -> unallocated array (check before UBound)
s = fso.ReadFile(path)                               ' whole file as a string (binary-safe Input)
fso.GetBaseName(p): fso.GetExtension(p) (".txt"): fso.FileNameFromPath(p): fso.GetParentFolder(p)
fso.GetFreeFileName(Environ$("TEMP"), ".tmp"): fso.SafeFileName(s): fso.DeleteFolder d   ' force by default

' --- clsCmnDlg (no OCX)
Dim dlg As New clsCmnDlg
f = dlg.OpenDialog(AllFiles, App.Path, "Pick a file", Me.hwnd)   ' "" on cancel (or set ErrorOnCancel)
f = dlg.SaveDialog(textFiles, , "Save as", True, Me.hwnd)
folder = dlg.FolderDialog(App.Path, Me.hwnd)
dlg.SetCustomFilter "Database (*.db)", "*.db"                    ' then use the CustomFilter enum value

' --- ModElevate
If IsVistaPlus() And Not IsProcessElevated() Then
    If IsUserAnAdministrator() Then RunElevated App.Path & "\" & App.EXEName & ".exe", essSW_SHOW, , Command$: End
End If

' --- RunAsTI (be an elevated admin first)
pid = LaunchAsTI("cmd.exe")                                      ' modRunAsTI
' modRunAsTIPoll: LaunchAsTI_Piped(cmdLine, tRes, ...) then poll ReadAvailablePipeText(tRes.hStdOutRead, s)
'                 while IsProcessStillRunning(tRes.hProcess); SendCtrlC(pid) to stop a console child.
```

## Rebuild the proof

```
cd code_lib\harness
powershell -ExecutionPolicy Bypass -File ..\..\tools\vbmake.ps1 libtest.vbp .
libtest.exe            (console build: prints PASS/FAIL lines, last line RESULT pass=19 fail=0)
powershell -ExecutionPolicy Bypass -File ..\..\tools\vbmake.ps1 titest.vbp .   (compile-only check of modRunAsTI)
```

The RunAsTI modules are compile-checked only. The harness never starts a SYSTEM process. The
file-system test works in `%TEMP%\vbai_libtest` and deletes it afterwards. `IsUserAnAdministrator` /
`IsProcessElevated` print whatever the current shell is (both `True` in an elevated agent session).
