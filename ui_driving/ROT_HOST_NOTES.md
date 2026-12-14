# ROT access: what it changes in the host app

To drive a VB6 app from a script, you register an object (`CDriver`) in the Running Object Table via
`CRemotelyScriptable`. A *private* VB6 class can't be handed out over COM. The ROT refuses it with
VB error 98, so `makeAllPublic` patches the exe's class table **in memory** first. That patch has
side effects on the **whole host project**, not just the driver. This file covers what changes and
what to modify in a host before you add ROT access.

Proof: `rot_typename_harness/` (console exe, **14/14 pass**, output in `expected_output.txt`).

## What `makeAllPublic(obj)` actually does

- `obj` is any VB6 object from *this* project (`Me` in a form, or any class instance). It is used only
  to find the project's object table.
- It sets the "public" flag (`&H800`) in the `objectType` of **every class module** in that table.
  That means all classes, not just the one you register: your driver, `CRemotelyScriptable`, and
  every unrelated class (`CFileSystem2`, data classes, ...). Forms, modules and UserControls are not touched.
- It returns the number of classes patched. A second call returns `0` because the flag is already set (verified).
- The patch is in memory only, in this process only. The exe file on disk is never modified.

## Side effects (all verified by the harness)

| After `makeAllPublic` | Result | Why it matters |
|---|---|---|
| `TypeName(x)` for any project class | **`"Object"`**, for every class in the project | Breaks every class-name check, **silently**. No error, just a different string. |
| ...for an instance created **before** the patch | also `"Object"` (the flag is read live) | Doesn't help to "patch later". The change is process-wide and immediate. |
| `TypeOf x Is CFoo` | still `True` | **Use this instead of `TypeName`.** |
| Method calls on patched classes | unchanged (`late.Ping` = `"pong"`) | Only identity-by-name breaks. |
| `Select Case TypeName(o)` / `Case "CFoo"` | falls through to `Case Else` | Typical silent failure: type dispatch tables and loaders take the wrong branch. |
| `RegisterObj` an instance created **before** the patch | still fails: errCode 3, `LastHResult = 0x800A0062` (VB error 98) | Whether an instance can be handed out is **fixed when it's created**, unlike `TypeName`. |
| `RegisterObj` an instance created **after** the patch | succeeds; `RemoveObj` revokes it | Hence the ordering rule below. |

Note the split: **`TypeName` changes for existing instances, ROT eligibility does not.** If you assume
the patch only affects new instances, you'll be surprised by `TypeName`. If you assume it's
fully live, you'll be surprised by error 98.

## Host modification checklist

1. **Order:** `rot.makeAllPublic(Me)` → `Set drv = New CDriver` → `rot.RegisterObj(drv, name, 0, ec)`.
   The driver must be created *after* the patch.
2. **Provide `SafeTypeName`.** `CRemotelyScriptable` calls `SafeTypeName(o)`, which the host must
   supply as a `Public Function` in a `.bas` (otherwise the compile fails with "Sub or Function not defined").
   Write it as a `TypeOf` ladder; see `template/modHost.bas`:
   ```vb
   Public Function SafeTypeName(o) As String
       If TypeOf o Is CDriver Then
           SafeTypeName = "CDriver"
       ElseIf TypeOf o Is CRemotelyScriptable Then
           SafeTypeName = "CRemotelyScriptable"
       Else
           SafeTypeName = TypeName(o)
       End If
   End Function
   ```
3. **Audit `TypeName` in the host, including every shared class and UserControl it compiles in.**
   `grep -n "TypeName(" *.bas *.cls *.frm *.ctl`. Every comparison against one of *this project's*
   class names must become `TypeOf x Is ClassName`. This includes `If TypeName(x) = "..."`,
   `Select Case TypeName(...)`, keys built from `TypeName`, and log or debug output (use `SafeTypeName`).
   `TypeName` of *external* objects (ADO `Recordset`, `Collection`, OCX controls) and of Variant
   subtypes is not affected, because those classes aren't in this project's object table.
4. **Gate the patch in a real app.** The test hosts in `template/` and `example_filterList/` always
   patch, which is fine for a harness. In a shipping app, run it only when automation is wanted (a
   `/rot` command-line switch, or `#If AUTOMATION Then` built with `vbmake.ps1 -Define "AUTOMATION=1"`).
   Normal runs then keep normal `TypeName` behavior and expose nothing.
5. **Keep the driver's public surface to simple types** (String/Long/Double/Boolean). A `Public`
   member typed as a private object (`Public host As frmHost`) is a suspected second cause of error 98.
   Use `Friend Property Set/Get` for host references.
6. **Remember who can call in.** Anything in the ROT is reachable from any process in the same
   desktop session. Register only in automation runs (point 4), call `RemoveObj` / let
   `Class_Terminate` revoke on exit, and don't expose methods that do more than the test needs.

## Rebuild the proof

```
cd ui_driving\rot_typename_harness
powershell -ExecutionPolicy Bypass -File ..\..\tools\vbmake.ps1 rottn.vbp .
rottn.exe          (console; last line RESULT pass=14 fail=0)
```

It uses `..\CRemotelyScriptable.cls` unmodified, plus one unrelated class `CFoo` to show that the patch
reaches classes that have nothing to do with the ROT. It registers a uniquely named moniker
(`vbai.RotTypeNameTest.<thread id>`) and revokes it before exiting.
