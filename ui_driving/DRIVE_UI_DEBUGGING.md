# Driving a live VB6 GUI from a script (ROT automation) — field notes

How to get **dynamic feedback** from a running VB6 app: drive its real UI, read its state,
time it from the inside, and run repeatable tests — all from PowerShell, while it runs.
Learned while profiling/fixing a filtering ListView usercontrol (30 s → 14 ms per filter at 10k
rows). Everything here was hit for real; the fixes are baked into the files in this folder.

```
ui_driving/
  DRIVE_UI_DEBUGGING.md     <- you are here
  ROT_HOST_NOTES.md         READ BEFORE adding ROT access to an app: what the patch changes host-wide
  rot_typename_harness/     proof of those side effects (console, 14/14 pass)
  CRemotelyScriptable.cls   ROT registration + "make private class public" patch (wqweto / dzzie)
  rot_client.ps1            PowerShell client: Start-App / drv <Method> / Get-AppTitles / Save-AppShot / Stop-App
  template/                 minimal compiling host: AppHost.vbp, frmHost.frm, CDriver.cls, modHost.bas
  example_filterList/       the full real harness (timing probe, A/B diff, PASS/FAIL checks, profiling)
```

---

## 1. The architecture (and why)

```
 PowerShell (any bitness)                         VB6 exe (32 bit, STA)
 ───────────────────────                          ─────────────────────────────────────
 rot_client.ps1                                   frmHost  (hosts the control/form under test)
   [VbRot]::Get("vbai.AppHost") ── ROT ──────────►  CDriver  (registered in ROT, Friend ref to frmHost)
   drv TypeText "abc" $true      ── IDispatch ───►    SendMessage WM_CHAR → real KeyPress/Change path
                                 ◄── ms (Double) ──   QPC timing measured inside the process
   drv Info / Items / Dump       ◄── strings ─────    state readers
```

* **Why ROT and not command-line batch?** Batch (`/script file`) is fine for regression runs, but
  ROT gives an interactive loop: poke, read, poke again, no rebuild. You can explore a bug live.
* **Why a driver class instead of exposing the form?** You control the surface: simple types only,
  timing built in, and it survives the marshaling rules below.
* **Why PowerShell?** Already there, late-binds IDispatch, can P/Invoke for window enumeration and
  screenshots. 64-bit PowerShell talks to the 32-bit exe fine (IDispatch marshals across bitness).

Quick start:
```powershell
powershell -ExecutionPolicy Bypass -File ..\tools\vbmake.ps1 template\AppHost.vbp template
. .\rot_client.ps1
Start-App -Fresh            # -> "pong pid=1234"
drv TypeText "hello" $true  # -> ms
drv Items                   # -> "hello"
Save-AppShot; Stop-App
```

---

## 2. ROT registration gotchas (CRemotelyScriptable)

| Symptom | Cause | Fix |
|---|---|---|
| `RegisterObj` returns False, errCode=3, `LastHResult = 0x800A0062` (VB error 98, "reference to a private object") | Object was created **before** `makeAllPublic` ran. The patch flips the class's objectType flag; it only affects **new instances**. | `rot.makeAllPublic(Me)` **first**, then `Set drv = New CDriver`, then `RegisterObj`. |
| Same 0x800A0062 even when ordered right | (suspected, removed while debugging) a **Public** member typed as a private object (`Public host As frmHost`). | Make it `Friend Property Set/Get`. Keep the public surface to String/Long/Double/Boolean. |
| Compile error `Sub or Function not defined` in CRemotelyScriptable | It calls `SafeTypeName()`, which its host project must supply. | Provide it (template `modHost.bas`). Use `TypeOf o Is X`, because after the patch `TypeName()` returns `"Object"` for **every** class in the project. See `ROT_HOST_NOTES.md`. |
| `If TypeName(x) = "CFoo"` / `Select Case TypeName` stops matching once automation is on, with no error | `makeAllPublic` flags **all** project classes public, and `TypeName` then returns `"Object"`, even for instances created earlier. | Replace with `TypeOf x Is CFoo`, and gate the patch behind an automation switch. Full checklist: **`ROT_HOST_NOTES.md`**. |
| `Public Const` in the form won't compile | Not allowed in object modules. | `Private Const`. |
| Can't see *why* it failed — the status label is blank to scripts | VB labels are windowless; no hwnd, no GetWindowText. | Put status in the **form caption** (readable via `Get-AppTitles`). Template does this, incl. `hr=0x...`. |

`LastHResult` was added to the class (read-only, additive) precisely so the failure above became
diagnosable — any time a COM call "just returns False", surface the HRESULT.

---

## 3. Driver design rules

1. **Simple types in and out.** Strings, Longs, Doubles, Booleans. Return multi-row data as one
   tab/CRLF string. No private objects in signatures (marshaling + error 98).
2. **Time inside the process** with QPC (`NowMs()`), return ms. Cross-process call overhead and
   PowerShell jitter otherwise swamp sub-10ms measurements.
3. **Drive the real input path.** `SendMessage hwnd, WM_CHAR, ...` into the actual TextBox fires
   KeyPress → Change exactly like a user, including Enter/Esc handling. Calling private handlers
   or setting `.Text` skips half the logic. Find child hwnds by class substring (`FindDescendant`):
   compiled names are `ThunderRT6TextBox`, `ThunderRT6UserControlDC`, `ListView20WndClass`
   (`ThunderTextBox` in the IDE). Use `visibleOnly` when a control stacks hidden siblings.
4. **Give the component a "done" signal.** Anything async (debounce Timer, DoEvents loops) needs a
   read-only `Busy` property; the driver's `WaitIdle` pumps `DoEvents` + `Sleep 1` until it's
   False (with a timeout). Without it you measure the wrong thing or read half-updated state.
5. **Add read-only instrumentation to the component** (`LastFilterMs`, `FilterRuns`, ...). Purely
   additive members don't break existing callers, and they let you separate "the work" from
   "wall time incl. debounce".
6. **Quit via a Timer.** You can't `Unload` the form inside an incoming COM call. `Quit` arms a
   50ms timer; the client also kills the process after a moment.
7. SendMessage is **synchronous**: keys arrive back-to-back with no message pumping between
   them. That's the *worst case* of fast typing — good for stress, but remember real typing lets
   timers/DoEvents run between keys.

---

## 4. Modal UI kills automation — detect it, then design it out

A `MsgBox`/`InputBox` inside a code path blocks the STA thread, so the client's next call hangs.

* **Detect:** enumerate the process's top-level windows (`Get-AppTitles`). A MsgBox appears as an
  extra window titled `App.Title` — **the same title as the hidden `ThunderRT6Main` window**, so
  compare the *count* against a baseline taken at startup (see `example_filterList\cmds.ps1`).
* **Design out:** add `Public Automation As Boolean` (default False) and route every
  programmatically reachable popup through one helper:
  ```vb
  Private Sub Alert(ByVal msg As String, Optional ByVal style As VbMsgBoxStyle = vbInformation)
      m_lastMessage = msg            'Property Get LastMessage
      RaiseEvent Message(msg)        'host can show it its own way
      If Not Automation Then MsgBox msg, style
  End Sub
  ```
  Leave menu-click-only prompts alone — a script never reaches them, only a human does.
  Bonus: results that used to be MsgBox-only (totals etc.) become **assertable** via LastMessage.

---

## 5. Observing the app

* **Form caption** = status channel (ROT result, pid, hr). `Get-AppTitles`.
* **Screenshot:** `Save-AppShot` → `PrintWindow` on the form hwnd → PNG, then *look at it* (an AI
  agent can Read the image). Caught nothing wrong this time, but it's the only check that a
  redraw-suppressed fill actually repainted and the sort survived.
  `Process.MainWindowHandle` is the hidden 0×0 ThunderRT6Main window — ask the driver for
  `FormHwnd` instead (`FindWindow` by caption was unreliable).
* **"It hangs" may be slow, not stuck:** check the process's CPU time and working set
  (`Get-Process X | select CPU,WS`). 603 s CPU + 2 GB WS turned a "hang" into an O(n²) bug.
* Run anything that might take minutes **in the background** and check on it, so one bad case
  doesn't eat your session.

---

## 6. Test patterns that paid off

**Scaling probe first.** Time the same op at 500/1k/2k/4k rows. ×2 rows → ×4 time = quadratic.
That one table found the main bug (a `push` inside the per-row loop that grew a term array by one
element per row, so row *k* scanned *k* copies of the same search term).

**A/B differential against the old code.** Build the pre-change version straight from git into a
second exe with the *same driver*:
```bash
git show <commit>:ucFilterList.ctl > test/old/ucFilterList.ctl   # + copy .ctx
# TestHost_old.vbp = TestHost.vbp with UserControl=old\ucFilterList.ctl, ExeName32="TestHost_old.exe"
```
Run identical inputs through both, compare visible rows **in order**. Label cases where a
difference is *expected* (new syntax); anything else unexpected = bug. This caught a real
regression in my rewrite (hex parsing) that hand tests missed. Note: my "expected" labels were
wrong twice — `CLng("&hFFFF")` on a **string** is 65535 (only the *literal* `&HFFFF` is -1).
Let the differential decide, don't trust your model of VB.

**PASS/FAIL checks with hand-computed expectations** for exact output formats (padding, messages,
clipboard via `Get-Clipboard`, "no new dialogs").

**Profile with conditional compilation.** Wrap probes in `#If FL_PROFILE Then ... #End If`, build
with `vbmake.ps1 ... -Define "FL_PROFILE=1"`. Zero cost in normal builds. Per-section QPC laps
showed the clone cost split (subitems 31µs, Add 9.5µs, map 5.6µs, color 0.3µs) — and that the
thing I was about to remove (colors) was irrelevant.

**Variant experiments:** `#If FL_CLONE = 1 Then ... #ElseIf FL_CLONE = 2 ...`, a script builds
each `-Define` and times it (`example_filterList\clone_exp.ps1`). Keep the winner, delete the rest.

**Drop-in verification for shared components:** copy the consuming project to a scratch dir
(`robocopy ... /XD .git` — exit code 1 means *success*), build it **unmodified first** (baseline),
then swap in the new component and build again. Never touch the real tree. Also grep the
consumer for every `ctlName.Member` and `ctlName_Event` to know which API actually matters.

---

## 7. PowerShell client pitfalls (all bitten this session)

* `fl` is the built-in alias for `Format-List` and **beats your function** → helper named `drv`.
* `if ($args)` drops a lone `""` → empty-string arguments silently vanish →
  `DISP_E_PARAMNOTOPTIONAL`. Test `$null -ne`.
* `$_` from a pipeline is PSObject-wrapped → `DISP_E_TYPEMISMATCH`. Unwrap `.psobject.BaseObject`.
* A VB **Sub** returns `$null`, which PowerShell appends to your *function's* output; your
  hashtable return becomes an array and every lookup is empty. Pipe Sub calls to `Out-Null`.
* `"text" + (fn -split "x")` style: `-split` after a function name is parsed as a parameter.
  Wrap: `((fn) -split "x")`.
* Each `powershell.exe` starts clean — `Add-Type` types don't persist across separate invocations.
  Keep everything in one dot-sourced file. Child shells need `-ExecutionPolicy Bypass`.
* Late-bound call that always works: `[System.__ComObject].InvokeMember(name, InvokeMethod, $null, $obj, $args)`.
  Optional VB params can simply be omitted from `$args`.

---

## 8. VB6 performance lessons (measured, not guessed)

* **Don't rebuild loop-invariant data per row** — parse the input once into a spec/UDT.
* `InStr(..., vbTextCompare)` is slow; `LCase$` the row once and compare `vbBinaryCompare`
  against pre-lowercased terms.
* Avoid raising errors on the hot path (`On Error` + `CLng` of junk); validate first.
* `DoEvents` per row is expensive (and `Count Mod 20 = 0` is *true forever* while Count is 0).
  Pump on a time budget: check every 256 rows, `DoEvents` if >50ms since the last one.
* `DoEvents` invites **reentrancy**: a keystroke can start a nested pass while the outer one is
  mid-loop. Use a generation counter; after `DoEvents`, if `myGen <> m_gen` bail out and don't
  touch shared state.
* Bulk filling a ListView: `WM_SETREDRAW` off + `.Sorted = False` during the fill (else every
  `Add` is a sorted insert), restore + one sort + `InvalidateRect` at the end.
* MSCOMCTL costs per row: `ListItems.Add` ~9.5µs; `li.ListSubItems.Add , , txt` ~4.6µs/cell vs
  `li.SubItems(i) = txt` ~7.7µs/cell; keyed `Collection.Add` ~5.6µs. Past ~10k matches the
  *copying*, not the searching, is the bottleneck.
* `ReDim Preserve` per element on a **string array** measured linear in practice (pointer copy),
  so the classic `push()` helper was fine for building output — measure before "fixing".
* Debounce by **predicted cost**, not row count: `scanRate*n + copyRate*expectedMatches`, with
  both rates learned from real passes, expected = currently visible rows (typing narrows).
  First keystroke on a big list → debounce; narrowing keystrokes on a small view → live.

---

## 9. New compile gotchas found (add to the main notes)

* **Module-level declarations after the first procedure** → `Only comments may appear after End
  Sub, End Function, or End Property`. All `Dim/Private x As` at module level go above procs.
* **Local variable with the same name as a Sub** (VB is case-insensitive: `Dim note` vs
  `Sub Note`) shadows the Sub inside that proc. Rename the local.
* `Private Type` and `Private Const` are fine in a UserControl/Form; `Public Const` is not.
* `CLng("&h" & s & "&")` (type suffix inside a *string*) raises a type mismatch; accumulate hex
  manually if you need full unsigned range control.
* Editing VB source from Python/sed: the IDE/normalizer can leave blank lines with or without
  indentation, so multi-line search strings spanning blank lines may not match. Anchor
  replacements on single, distinctive lines.
