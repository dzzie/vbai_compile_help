# Self-registering startup: start from `Sub Main`

Technique: [VB6 Self Register OCXs](https://sandsprite.com/blogs/index.php?uid=11&pid=328) (sandsprite).
Drop-in implementation: **`templates/modSelfReg.bas`** (verified, see below).

## The problem

A VB6 app that uses an ActiveX DLL or OCX breaks on any machine where that component isn't registered:

- an **OCX** on a form: the app dies the moment that form is shown (it loads on demand at first show);
- an **ActiveX DLL** class: `New cFoo` raises **429** "ActiveX component can't create object"
  (or **53**/**48** if the registered path points at a missing or broken file).

Installers and `.bat` files with `regsvr32` are fragile. On 64-bit Windows a batch file runs the
**64-bit** `cmd`/`regsvr32`, which is the wrong one for x86 COM servers.

## The trick

Make the startup object **`Sub Main`** (Project → Properties → Startup Object, or
`Startup="Sub Main"` in the `.vbp`), with a `Public Sub Main` in a **standard module**. `Sub Main` runs
before any form, and VB only resolves a class or OCX the first time it is used. So Main can:

1. **Preload** plain stdcall DLLs from `App.Path` by full path (`LoadLibrary`). The loaded copy is
   the one every later `Declare` binds to, including Declares inside your ActiveX DLLs, and it works
   in the IDE too.
2. **Test** each COM dependency:
   - ActiveX DLL: `CreateObject("Project.Class")` in an error trap. This proves it is registered,
     the file exists, and its own dependencies load.
   - OCX: look up `HKCR\TypeLib\{guid}\maj.min\0\win32` and check that the file exists (the
     GUID and version are in your `.vbp`'s `Object=` line). An OCX's controls usually can't be
     created with `CreateObject`.
3. **Register** whatever failed, from the copy in `App.Path`:
   - **In-process first:** `LoadLibrary` → `GetProcAddress("DllRegisterServer")` → call it with
     `oleaut32!DispCallFunc` (stdcall, no args, returns an HRESULT). No `regsvr32` is needed. This works
     when the process is already admin or elevated.
   - **Not admin:** `ShellExecuteEx` with verb `"runas"` on `regsvr32.exe /s "<path>"` and
     `SEE_MASK_NOCLOSEPROCESS`, then wait on the process and read its exit code. That gives one UAC
     prompt. A VB6 exe is a **32-bit process**, so plain `regsvr32.exe` resolves (WOW64 redirection) to
     `SysWOW64\regsvr32.exe`, the right one for x86 servers. This is the post's main point.
4. **Re-test**, then `Form1.Show`. If anything still fails, show one clear message (which file, the
   `regsvr32` command to run) and `End`. Don't let the user hit an unexplained crash on form load.

Add `/check` (log status and exit) and `/register` (force re-register and exit) switches. They make
the whole thing scriptable, so an agent can test it headless.

## Using the template

1. Add `templates/modSelfReg.bas` to the project and set the startup to `Sub Main`.
2. Edit the `CONFIG` block in `Main`:
   ```vb
   PreloadDll "sqlite3_vb6.dll"                                  ' plain DLLs
   EnsureComServer "sqlite4vb.dll", "SqlLite4VB.cSQLite"         ' ActiveX DLL file + a creatable ProgID
   EnsureTypeLib "mscomctl.ocx", "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}", "2.0"   ' OCX
   ```
   ProgID = the server project's `Name=` + `.` + class name (`HKCR\<ProgID>\Clsid` exists once registered).
3. Point `StartForm` at your main form.
4. Ship the DLLs/OCXs **next to the exe**. Everything else is automatic.

## Verified (agent session, elevated, Win10 x64)

Template built with `vbmake.ps1` into a scratch dir holding a copy of `sqlite4vb.dll`, then:

| Scenario | `startup.log` |
|---|---|
| `/check`, already registered | `SqlLite4VB.cSQLite OK`, `mscomctl.ocx OK (...SysWow64\mscomctl.ocx)` |
| `regsvr32 /u` the lib, `/check` | `sqlite4vb.dll: DllRegisterServer OK -> SqlLite4VB.cSQLite OK` |
| `/register` | re-registers even though it was OK |
| unregistered again, normal start | registers, then `Form1` loads |

A real app (the NemesIIS viewer) shipped the same way showed its full data grid after starting unregistered.
**Not verified:** the non-admin `runas` fallback. The agent shell was already elevated, so the UAC path
never triggered. Test it by double-clicking from a normal Explorer session after `regsvr32 /u`.

## Gotchas

- **Testing re-points the registration.** `DllRegisterServer` writes *this file's* path into
  `HKCR\CLSID\...\InprocServer32` and `HKCR\TypeLib`. If you test against a scratch copy, the IDE's
  project reference now resolves to that copy. Afterwards, re-register the real dev DLL
  (`C:\Windows\SysWOW64\regsvr32 /s "<dev path>"`) and check the TypeLib `win32` value.
- `regsvr32 /u` of a VB6 ActiveX DLL removes the ProgID, CLSIDs **and** the TypeLib key, which is a
  clean "unregistered" state to test against.
- `IsUserAnAdmin()` is true in an elevated process. In that case don't relaunch elevated: the
  in-process call already had the rights, so a failure there is a real failure (bad file, missing dependency).
- `Declare ... As Long` for `IsUserAnAdmin` (it returns a C `BOOL`); see `gotchas/declare-and-c-dll-traps.md`.
- The post's caveat still applies: this only works if nothing touches the component **before**
  `Sub Main` checks it. If a class creates the component in its own initialization, `Sub Main` must
  run before that class is first used. A `Dim x As New cFoo` at module level is fine (it is lazy). A
  form with the OCX that loads earlier is not.
- Writing to `HKCR` needs admin, which is why the UAC fallback exists. Per-user (HKCU) registration
  is a different technique and isn't covered here.
- `ModElevate.RunElevated` (in `code_lib/`) does **not** wait, so it can't tell you whether
  registration worked. Use `RunElevatedWait` from the template.
