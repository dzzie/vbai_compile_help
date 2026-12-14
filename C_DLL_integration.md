# VB6 + C DLLs: building, calling, passing data, debugging

The deep reference for any task where VB6 code calls a C/C++ DLL you build (or C calls back into VB).
The VB side is a `Declare` statement; the C side is a plain stdcall export. Almost every bug in this
area is a data passing bug: the runtime silently converts strings, `Boolean` is not `BOOL`, a struct
is laid out differently, or someone frees memory they do not own.

Read `gotchas/declare-and-c-dll-traps.md` first for the short list. Human-oriented background with
more prose: <https://sandsprite.com/CodeStuff/Why_I_Still_Use_VB6/> ("VB6 / C Interop Notes").

> **Verified.** `c_dll_harness/` is a C DLL plus a VB6 console harness that exercises every rule
> in this file (strings, Variants, arrays, UDTs, callbacks, error numbers, leaks, cdecl, crashes).
> Its recorded output is `c_dll_harness/expected_output.txt` (Windows 10, 2026-12-02).
> Statements marked **(measured)** quote that output. Rebuild and rerun any time you doubt one:
> `powershell -ExecutionPolicy Bypass -File c_dll_harness\run_all.ps1` (elevated). If the harness
> ever disagrees with this file, the harness wins; fix this file.

---

## 1. Build the DLL so VB can call it

### Must haves
- **x86.** VB6 is 32 bit only. Build with the x86 toolset (`vcvarsall.bat x86`). Check with
  `dumpbin /headers x.dll | findstr machine` (want `14C machine (x86)`) or the PowerShell PE check
  in `VB6_compile_and_test_notes.md` §8.
- **`__stdcall`** on every export VB calls. VB cannot call `__cdecl` (see §8 for what happens).
  `cl /Gz` makes stdcall the default if you prefer.
- **Undecorated export names.** A stdcall function is decorated (`_AddTwo@8` in C,
  `?AddTwo@@YGHHH@Z` in C++). VB looks up the plain name. Either:
  - list them in a `.def` file (`EXPORTS` then one name per line), link with `/DEF:x.def`; or
  - put a pragma in each function:
    ```c
    #define EXPORT comment(linker, "/EXPORT:" __FUNCTION__ "=" __FUNCDNAME__)
    int __stdcall AddTwo(int a, int b) {
    #pragma EXPORT
        return a + b;
    }
    ```
    Keep the spaces between the string pieces. The old form `"/EXPORT:"__FUNCTION__` (no spaces)
    can fail on newer compilers.
- **Verify the names:** `dumpbin /exports x.dll`. Every name VB declares must appear exactly
  (case sensitive). A mismatch is runtime error 453, not a compile error.
- **Static CRT (`/MT`)** so the DLL does not need a VC++ runtime installed on the target. A `/MD`
  DLL fails to load on machines without the matching redistributable (error 48 or 53, see §7).

### Command line build
```bat
call "<VS>\VC\Auxiliary\Build\vcvarsall.bat" x86
cl /nologo /W3 /O2 /MT /LD mylib.c /link /DEF:mylib.def oleaut32.lib /OUT:mylib.dll
dumpbin /nologo /exports mylib.dll
```
`oleaut32.lib` is needed for any `SysAllocString*`, `Variant*` or `SafeArray*` call.
`c_dll_harness/build.bat` is a working version that finds Visual Studio with vswhere.

### When the machine has no Windows SDK / UCRT
If `cl` exists but `windows.h` (or `string.h`, `ctype.h`) cannot be opened, the Windows 10 SDK is
not installed. Look for an older SDK (`C:\Program Files\Microsoft SDKs\Windows\v6.0A`,
`v7.0A`...). With only an old SDK and no UCRT you can still build a DLL that uses **no C runtime
functions at all** (use `lstrlenA/W`, `lstrcpyA`, a byte copy loop instead of `memcpy`,
`FIELD_OFFSET` instead of `offsetof`, `ULARGE_INTEGER` instead of 64 bit shifts):
```
set INCLUDE=<VC>\include;<SDK>\Include;<dir with empty ctype.h, string.h, stdlib.h>
set LIB=<VC>\lib\x86;<SDK>\Lib
cl /nologo /W3 /Od /GS- /LD mylib.c fltused.c /link /NOENTRY /NODEFAULTLIB /SAFESEH:NO /DEF:mylib.def kernel32.lib oleaut32.lib
```
where `fltused.c` is the one line `int _fltused = 1;` (needed as soon as you touch a `double`).
`/Od` stops the optimizer turning copy loops into `memcpy` calls. `__try/__except` needs CRT
support code and is not available this way. This is how `c_dll_harness/cdlltest.dll` was built.
Prefer installing the SDK if you are allowed to.

### Smoke test before VB ever sees it
Call one export from **32 bit** PowerShell (`C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe`)
with `Add-Type` + `[DllImport(..., CallingConvention=StdCall)]`. If that fails, VB will too, and
the error text is far more useful. See `VB6_compile_and_test_notes.md` §8.

---

## 2. Make VB find and release the DLL

- `Declare ... Lib "mylib.dll"` loads on the **first call**, using the normal LoadLibrary search:
  the exe's folder, system folders, current folder, PATH. For a compiled harness, put the DLL next
  to the exe. In the **IDE** "the exe's folder" is the VB98 folder, so the DLL is not found
  (error 53) unless you preload it.
- **Preload by full path** (works in the IDE and compiled): once a module is loaded, the Declare's
  LoadLibrary by base name returns it.
  ```vb
  Private Declare Function LoadLibrary Lib "kernel32" Alias "LoadLibraryA" (ByVal f As String) As Long
  If LoadLibrary(App.Path & "\mylib.dll") = 0 Then Err.Raise 53, , "mylib.dll"
  ```
  Do it in `Sub Main` / `Form_Load`, before the first call.
- **Rebuilding the DLL while VB holds it fails** (`LNK1104: cannot open file`). A compiled harness
  releases it when it exits. The IDE keeps it until the IDE closes. In an agent loop, test through a
  compiled exe, not the IDE. (The IDE workaround is `FreeLibrary GetModuleHandle("mylib.dll")` in
  `Form_Unload`, IDE only.)
- **Errors from C:** if the C code calls `SetLastError`, read `Err.LastDllError` in VB. Never
  declare and call `GetLastError` yourself: the runtime makes API calls in between and clobbers it.

---

## 3. Numbers

| VB `Declare` | C | Notes |
|---|---|---|
| `ByVal x As Byte` | `unsigned char`, `BYTE` | |
| `ByVal x As Integer` | `short`, `WORD` | VB Integer is 16 bit. **Not** C `int`. |
| `ByVal x As Long` | `int`, `long`, `DWORD`, `UINT`, `HANDLE`, `HWND`, any pointer | No unsigned types in VB: > 0x7FFFFFFF shows negative. |
| `ByVal x As Single` / `Double` | `float` / `double` | |
| `ByVal x As Currency` | `__int64` raw bits | Currency = int64 scaled by 10,000. Raw 64 bit 12345 shows as 1.2345 in VB. Use `CopyMemory` to see the raw bytes. |
| `ByVal x As Boolean` | `VARIANT_BOOL` (`short`) | True = -1. **A Win32 `BOOL` is 4 bytes with TRUE = 1: declare it `As Long`.** |
| `Function F() As Byte` | C/C++ `bool` (1 byte, in AL) | **Not `As Boolean`.** **(measured:** a C `bool` false with junk above AL returned 4608 into `As Boolean`, i.e. True; `As Byte` read 0.**)** Better: return `int` from C, declare `As Long`. |
| `ByVal x As Date` | `DATE` (`double`) | |
| `x As Long` (ByRef, the default) | `long*` | Every ByRef argument is a pointer. Forgetting `ByVal` passes an address where C wanted a value. |

The Boolean trap in practice: C returns `TRUE` (1) into a `Declare ... As Boolean`. `CBool` looks
fine, but `Not x` is `Not 1` = -2, which is non-zero, so `If Not x Then` runs **although x is
"True"**. Declare BOOL returns `As Long` and test `<> 0`. **(measured:** `CInt(x)=1  CInt(Not x)=-2`,
the `If Not x` branch ran; a real `VARIANT_BOOL` gave `-1` / `0`.**)**

---

## 4. Strings (where most bugs live)

VB strings are unicode BSTRs. A `Declare` was built for the ANSI Win32 API, so the runtime converts.

### What a Declare does
| VB | C receives | Conversion |
|---|---|---|
| `ByVal s As String` | `char*` (actually the chars of an **ANSI temp BSTR**) | unicode → ANSI copy before, ANSI → unicode copy back after. C may edit in place. |
| `s As String` (ByRef) | `BSTR*` to the ANSI temp | same; C may free it and store a new one |
| `Function ... As String` | C returns a BSTR | runtime assumes it holds **ANSI** bytes, widens to unicode, frees the original |
| `vbNullString` | `NULL` | |
| `""` | pointer to an empty string | |

Consequences:
- **Non-ANSI characters are lost** on the way in. Windows "best fit" maps a character to an ANSI
  lookalike when one exists, otherwise `?`. **(measured:** `ChrW(&H3A9)` (Greek Omega) arrived in C
  as `O`, byte 79, not `?`.**)** So a lossy conversion can look like valid text: test with real
  non-Latin input, not by searching for `?`.
- **Buffer sizes: use `Len`, never `LenB`.** C sees the ANSI copy: one byte per char. Passing
  `LenB(s)` tells C the buffer is twice its real size, a buffer overflow waiting to happen.
- Because the temp is a real BSTR, `SysStringByteLen((BSTR)psz)` works on a `char*` from a VB
  Declare (only from VB, never from other C callers).
- Fixed buffers: `s = Space$(260)`, pass `s, Len(s)`, then cut at the first `vbNullChar`.

### Recipes (C side shown, VB declare in the comment)
```c
// Declare Sub SetString Lib "x" (s As String)       -- change length from C
void __stdcall SetString(BSTR* pbs) {
    const char* s = "new value of any length";
    SysFreeString(*pbs);
    *pbs = SysAllocStringByteLen(s, (UINT)lstrlenA(s));   // ANSI bytes in a BSTR
}
// Declare Function GetName Lib "x" () As String     -- return a string
BSTR __stdcall GetName(void) {
    const char* s = "hello";
    return SysAllocStringByteLen(s, (UINT)lstrlenA(s));   // NOT SysAllocString(L"...")
}
```
- Returning `SysAllocString(L"...")` (a real unicode BSTR) through `As String` widens it a
  second time: every other char comes back as a null and `Len` doubles. **(measured:** `"wide
  return"` came back as `w{0}i{0}d{0}e{0}...` with `Len=22`.**)** It does **not** leak: the
  runtime frees the original **(measured:** +0 KB over 200,000 calls**)**. It is just wrong.
- `SysAllocString`/`SysReAllocString` called with a plain `char*` compiles in C (loose types) and
  often seems to work. It is wrong: those functions scan for a two byte null. Use
  `SysAllocStringByteLen` for ANSI.

### Skipping the conversion (when you own the C side)
In order of preference:
1. **Variant** (`v As Variant` → `VARIANT*`). Never converted. `VariantClear(pv)` then
   `pv->vt = VT_BSTR; pv->bstrVal = SysAllocString(L"...");`. Unicode both ways, any length.
2. **`StrPtr(s)`** with `ByVal p As Long` → `const wchar_t*`, read only. `StrPtr` of an unset
   string is 0, so C gets NULL.
3. **`VarPtr(s)`** with `ByVal pp As Long` → the real unicode `BSTR*`. C may `SysFreeString(*pp)`
   and store a new `SysAllocString*` result.
4. **Take ownership of a returned unicode BSTR:** declare the return `As Long`, then
   `s = vbNullString: CopyMemory ByVal VarPtr(s), p, 4`. The target must be empty first or its
   old string leaks. Works, but fragile; prefer 1.
5. **Type library declares** (`[dllname("x.dll")] module x { [entry("F")] BSTR __stdcall F([in] LPWSTR s); }`,
   compiled with `midl /mktyplib203`, referenced from the .vbp). No conversion at all, VB frees
   returned BSTRs. Compile time only, nothing to ship.

### UTF-8 and binary
- UTF-8 for C libraries: `WideCharToMultiByte(CP_UTF8, 0, StrPtr(s), Len(s), b(0), UBound(b), 0, 0)`
  into a byte array sized `4 * Len(s) + 1`, pass `VarPtr(b(0))` or `b(0)`.
- **Never move binary data in a String.** The ANSI round trip uses the system code page and mangles
  bytes on multi-byte locales. Use Byte arrays (§6).

---

## 5. Variants

- `v As Variant` (ByRef) → `VARIANT*`, no conversion.
- **Check `vt` including the `VT_BYREF` flag.** Passing a **variable** to a `v As Variant` Declare
  parameter gives C a reference to it; passing an **expression or a Variant** gives the value.
  **(measured:** `Long` variable -> `&H4003` (`VT_BYREF|VT_I4`), `Variant()` variable -> `&H600C`
  (`VT_BYREF|VT_ARRAY|VT_VARIANT`, data behind `pparray`), `Array(1,2)` or a Variant holding an
  array -> `&H200C` (data in `parray`), `CVar(5&)` -> `&H3`.**)** Handle both forms, or strip
  `VT_BYREF` with `VariantCopyInd` first.
- **Output Variants: `VariantClear` first**, or whatever the caller had in it leaks.
- Returning `VARIANT` by value with `Declare ... As Variant` works; the caller owns it.
- C++ `_variant_t` / `_bstr_t` conversions throw `_com_error` on failure (a large Currency into an
  int, an object into a number). An exception escaping into VB kills the process: `try/catch` them.
- `SafeArrayGetElement` hands you a copy you own: clear it after each use in a loop.

---

## 6. Arrays

| VB | C | Use |
|---|---|---|
| `first As Long`, call with `a(0)` | `long*` | Raw buffer. Fastest. Pass the count: `UBound - LBound + 1` (passing `UBound` drops the last element). C must not keep the pointer. |
| `buf As Byte`, call with `b(0)` | `unsigned char*` | Byte buffers for C to read or fill. |
| `arr() As Long` | `SAFEARRAY**` | Carries bounds and element size. A dynamic array never `ReDim`'d arrives as NULL. Validate `SafeArrayGetDim` and `cbElements`, use `SafeArrayAccessData` / `UnaccessData`. |
| `Function F() As Byte()` | return `SAFEARRAY*` | C creates `SafeArrayCreateVector(VT_UI1, 0, n)`, VB owns it. NULL comes back as an empty array. |
| `b() As Byte`, C fills it | `SAFEARRAY**` | If `*ppsa` is not NULL: refuse if `fFeatures & (FADF_FIXEDSIZE|FADF_STATIC|FADF_EMBEDDED)` (a `Dim b(10)` array), else `SafeArrayDestroy` it, then store the new array. **(measured:** `fFeatures` = `&H92` for `Dim b(3)`, `&H80` for `ReDim b(9)`; replacing a dynamic array that held data: +0 KB over 200,000 calls.**)** |
| strings out | `VARIANT*` holding `VT_ARRAY|VT_BSTR` | Simplest list of strings. `SafeArrayPutElement(psa, &i, bstr)` stores a copy (pass the BSTR itself). In VB: `Dim s() As String: s = v`. |

- Use **`VT_UI1`** for VB Byte arrays (`VT_I1` is signed char, which VB does not have).
- `String()` arrays passed through a Declare get the ANSI treatment, and an array **created inside
  the DLL is not converted back** (VB5DLL notes). Use the Variant route instead.

---

## 7. UDTs, callbacks, objects

**UDTs**
- ByRef only (`t As MyType` → `struct*`). Declares can also **return** a UDT.
- VB lays UDTs out with **4 byte alignment**: wrap the C struct in `#pragma pack(push, 4)` /
  `#pragma pack(pop)`. **(measured:** `{Byte, Long, Integer, Double, String*5, Long}` with
  `pack(4)`: C `sizeof` 32, offsets 4/8/12/20/28, every field round-tripped. With the compiler
  default: `sizeof` 40, C wrote the `Double` at 16 and the last `Long` at 32, so VB saw neither
  change. C wrote **past the end** of the 32 byte copy VB passed: silent memory corruption, not
  just a wrong value.**)**
- Do not size C structs from VB: `Len(t)` is the packed `Put` file size and `LenB(t)` is VB's own
  in-memory size with unicode strings. **(measured:** `Len`=24, `LenB`=36, C `sizeof`=32.**)**
- A Declare converts strings inside the UDT too: `String * 5` arrives as `char[5]`, a variable
  `String` member as a pointer to an ANSI BSTR.
- Fixed size array members are inline; dynamic array members are `SAFEARRAY*`.

**Callbacks**
- `AddressOf` works only on procedures in a `.bas` module. Pass `ByVal fn As Long`.
- The VB signature must match the C typedef exactly, value arguments `ByVal`, C typedef `__stdcall`.
- Only call back on the thread that called into C. A callback from another thread crashes.
- **From a worker thread (or with no callback at all): `SendMessage(hwndVB, WM_COPYDATA, ...)`.**
  Windows delivers it on the window's thread (VB's UI thread), so the message queue does the cross
  thread synchronization; the sender blocks until VB handled it. VB subclasses a form and handles
  `WM_COPYDATA` (&H4A), copying `lpData` immediately (valid only during the message). Use
  `SendMessage`, never `PostMessage` (data is only copied for a sent `WM_COPYDATA`). Pass `Me.hWnd`
  to C up front. Works across processes too.
  A thread waiting inside `SendMessage` still handles messages sent to it, so request/reply
  ping-pong (VB sends, the handler sends data back before returning) nests as one call chain.
  Only a non-pumping wait deadlocks: VB in `WaitForSingleObject`/`Sleep` while the worker sends
  to it. Use `MsgWaitForMultipleObjects`, a `DoEvents` loop, or `SendMessageTimeout`.
  Vista+: a lower integrity sender to a higher integrity window is blocked unless the receiver
  calls `ChangeWindowMessageFilterEx(hwnd, WM_COPYDATA, MSGFLT_ALLOW, 0)`.
  Sample with C/C#/Java/Delphi/Python clients: <https://sandsprite.com/openSource.php?id=70&expand=6>.
- Errors cannot unwind through C: put `On Error` handling inside every callback.
- In the IDE, never stop or `End` while a callback is on the stack.

**Objects**
- `ByVal o As Object` → `IDispatch*`, `ByVal o As IUnknown` → `IUnknown*`, `ByVal p As Long` with
  `ObjPtr(o)` → raw pointer. C borrows it for the call: `AddRef` to keep it, `Release` only what
  you AddRef'd or QueryInterface'd.
- Never pass a class `Public` field ByRef to C (`gotchas/class-public-member-is-a-property.md`).

---

## 8. Runtime errors and what they mean

| Symptom | Usual cause |
|---|---|
| Error 53 "File not found: x.dll" | DLL not in the search path (IDE: always, unless preloaded), **or** a DLL it depends on is missing (a `/MD` CRT, another DLL). Check with `dumpbin /dependents`. |
| Error 48 "Error in loading DLL" | Wrong bitness (x64 DLL), corrupt file, or a dependency failed to initialize. |
| Error 453 "Can't find DLL entry point F in x.dll" | Name not exported undecorated (see §1), or case mismatch, or wrong `Alias`. |
| Error 49 "Bad DLL calling convention" | IDE only: argument count/size mismatch or a `__cdecl` export. A compiled exe does not check. Args go on the stack either way (no registers on x86), so the call itself works; the difference is cleanup. Compiled VB pushes the args and never pops them, so each cdecl call leaves its args on the stack until the procedure's epilogue does `mov esp,ebp`. **(measured:** 100,000 calls in one procedure returned correct results; 200,000 raised Err 28 "Out of stack space" after 129,420 calls = 8 bytes x 129,420 = the exe's 1 MB stack.**)** The epilogue also pops EDI/ESI/EBX from the drifted stack before that reset (seen in the disassembly), so the caller gets garbage in its saved registers. Never ship a cdecl Declare. |
| Process vanishes, no VB error | Access violation or stack corruption inside C. `On Error` cannot catch it. **(measured:** with `On Error GoTo` active the process ended at the call, printed nothing more, and returned **exit code 0**.**)** A harness must print a final `DONE` line and check for it; never trust the exit code. |
| Garbage after a certain struct field | Packing mismatch (§7). |
| Every other character is a null | Unicode BSTR returned through `As String` (§4). |
| `?` instead of non-English characters | ANSI conversion of a Declare String (§4). |

Defensive C: wrap risky exports in `__try / __except(EXCEPTION_EXECUTE_HANDLER)` and return an
error code, so a bad pointer becomes a return value instead of a dead process (needs the CRT, see §1).

---

## 9. Linking C into the VB exe instead of shipping a DLL

The undocumented `[VBCompiler]` section of the `.vbp` passes switches to LINK:
```
[VBCompiler]
LinkSwitches=mycode.obj
LinkSwitches=/EXPORT:MyFunction
```
Linked-in functions exported this way can be called with `Declare ... Lib "myapp.exe"` (compiled)
while the IDE uses the same code built as a DLL. A directly linked call has no Declare, so no string
conversion: the same C function can behave differently in the IDE and compiled. C code that imports
Win32 functions may need `KERNEL32.LIB /OPT:NOREF` added, or a corrupted exe results. Full
write-up: <https://sandsprite.com/CodeStuff/Why_I_Still_Use_VB6/Link_C_Obj_Files_into_VB.html>.

---

## 10. Designing the C API for VB (patterns from real projects)

Taken from four working projects: YaraWorkBench (libyara behind `yhelp.dll`), duk4vb (Duktape JS
engine + debugger, <https://github.com/dzzie/duk4vb>), py4vb (embedded Python 3.11) and dynproxy
(dynamic COM, <https://github.com/dzzie/js4vb/tree/master/dynproxy>). When an agent is asked to
wrap a C library for VB, default to these.

**Shape of the API**
- **Facade, not bindings.** Put the C library's lifecycle (create/compile/scan/destroy, structs,
  callbacks with C struct arguments) in a small helper DLL. VB gets a few calls taking numbers and
  strings. YaraWorkBench's direct-from-VB libyara attempt crashed; the facade
  (`testFile(rule, data, path)`) works.
- **Opaque handles.** Engine contexts and objects come back as `Long`; VB stores and passes them
  back, only C dereferences them.
- **One opcode export.** `DukOp(op, ctx, arg1, sArg)`, `PyOp`, `yr_op` switch on an operation
  number. One Declare + an Enum + `Optional` args instead of dozens of Declares.
- **One typed callback.** `int __stdcall cb(int type, char* msg)`; VB `Select Case type`. Register
  every callback in one `SetCallBacks(...)` call. Format messages in C (`printf` style).
- **The callback's return value controls C.** Return -1 to abort a scan, 1 to stop a script (timeout
  check). This is how VB gets a Cancel button for long C work without threads.
- **Save/restore `GetLastError` around any call into VB** (`dwErr = GetLastError(); ...;
  SetLastError(dwErr)`); the VB callback clobbers it.

**Strings out of C**
- "Last string" buffer: C `strdup`s the result into a global (freeing the previous one), returns
  the pointer, VB copies it with `lstrlenA` + `CopyMemory` + `StrConv(b, vbUnicode)`. The pointer
  is valid only until the next call. C allocates and frees; nothing crosses ownership.
- For non-ANSI text, return a unicode BSTR in an out `VARIANT*` instead (§4).

**Re-entrancy: VB calling into C from inside a callback** is fine (same thread, engine waiting).
duk4vb's host resolver: C calls VB with `(name, ctx, argCount, hInst)`, VB reads args with
`DukOp(opd_GetString, ctx, index)`, pushes the result with `DukOp(opd_PushStr, ctx, 0, value)`,
returns 1 if it pushed a value.

**Debugger wiring** (duk4vb)
- Engine debug transport = two callbacks (read command / write data) implemented in VB.
- **Pause = block in the read callback** with `Do: DoEvents: Sleep 20: Loop Until ready`. UI stays
  live; copy the queued command into the C buffer and return its length.
- **Synchronous query while paused:** queue the request, call into the DLL to make the engine
  process one message (`opd_dbgTriggerRead`); the engine reads the request and answers through the
  write callback before the call returns.
- Call the engine's "cooperate" function periodically from the wait loop.
- Without engine support (py4vb): inject a `sys.settrace` tracer that calls an embedded C function
  that forwards to a VB callback; pause by blocking in that callback.

**Lifetime**
- Wrapper finalizer → callback telling VB to release the COM object it handed out (duk4vb
  `cb_ReleaseObj`), or expose refcount ops (`incref`/`decref`) to VB (py4vb).
- Taking ownership of an AddRef'd `IDispatch*` from C:
  `CopyMemory ObjectFromPtr, p, 4&` into an empty `Object` (no AddRef). Same idea as the BSTR
  ownership trick; never do it with a pointer C did not AddRef for you.

**Protect the host process**
- Engines call `exit()`, print to stdout, and run forever. Redirect output to the callback
  (Python: replace `sys.stdout/stderr`; Duktape: override `fwrite`), replace `exit/quit/sys.exit`
  with `raise KeyboardInterrupt`, use the engine's interrupt hook for timeouts, and make the fatal
  handler report through the callback before it exits (it must not return).
- Do not abort during engine creation (Duktape's timeout check is ignored while the heap is created).

**Optional / decorated exports**
- Check `GetProcAddress` before calling an export that may not exist (avoids error 453).
- A decorated stdcall export can still be declared: `Alias "_SetTimeoutCallBack@4"`.

**CRT sharing**
- `/MT` by default. If C passes CRT objects (`FILE*`, `malloc` memory) to another DLL, both must use
  the same dynamic CRT (`/MD`, same version) — py4vb + `python311.dll`. Free memory in the module
  that allocated it.

**Callbacks into VB objects instead of AddressOf** (dynproxy)
- VB passes `ObjPtr(handlerObject)`; C calls a public method by name via `IDispatch`
  (`OnEvent`, `ResolveGetID`, `ResolveInvoke(name, flags, args())`). No .bas requirement, per
  instance state. Used for dynamic proxy objects and a universal event sink (late bound `WithEvents`;
  does not work for VB intrinsic controls, which fire vtable events).

**`CallByNameEx`** (dynproxy) — when VB code must invoke by name with a runtime-length argument list:
- signature `(IUnknown*, char* name, WORD flags, SAFEARRAY** args, VARIANT* result, VARIANT_BOOL* isObject)`,
  returns HRESULT instead of raising.
- reverse the args into `DISPPARAMS.rgvarg`, `VariantCopyInd` each one, and for a property put pass
  `DISPID_PROPERTYPUT` as the single named argument (else `DISP_E_PARAMNOTFOUND`).
- VB empty argument list: `ReDim args(0 To -1)`.

**Cross-process request/reply over `WM_COPYDATA`** (IDASrvr: VB6 script host driving a 64 bit
IDA Pro plugin, <https://sandsprite.com/blogs/index.php?uid=7&pid=361>)
- Command `"name:arg1:...:replyHwnd"`; the server's handler sends the answer to `replyHwnd` with its
  own `WM_COPYDATA` *before returning*, so the client's `SendMessage` returns with the reply already
  stored by its subclassed handler. Small ints can be the `SendMessage` return value.
- Lists: several reply messages then a `DONE` terminator; the client appends.
- Fast path: a second `RegisterWindowMessage` message with op in `wParam`, arg in `lParam`, result in
  `LRESULT`.
- Discovery: server stores its hwnd in `HKCU\Software\VB and VBA Program Settings\IPC\Handles`
  (VB reads it with `GetSetting("IPC","Handles",name)`); for all instances, `SendMessageTimeout` a
  registered message to `HWND_BROADCAST` with the client hwnd in `wParam`, servers answer with theirs
  in `lParam`.
- Bitness bridge: a 32 bit VB process can drive a 64 bit process this way (it can never load a 64
  bit DLL). `wParam`/`lParam`/`LRESULT` are 32 bit from a 32 bit caller, so send 64 bit values as text.
- Server side: copy the payload into a fixed buffer (cap the length, null terminate) before parsing;
  wrap the handler in try/catch.

**More from the sandsprite Coders Corner blog**
- **Create a `VBA.Collection` in C:** not creatable via `CoCreateInstance`; call msvbvm60's
  `__vbaNew2(&desc, &out)` with `desc = {0, &CLSID_Collection {A4C4671C-499F-101B-BB78-00AA00383CBB},
  &IID__Collection {A4C46780-499F-101B-BB78-00AA00383CBB}, 0}`. Outside a VB process call
  `CreateIExprSrvObj(0,4,0)` first. Source: <https://github.com/dzzie/tests/blob/master/create_vb6_collection_from_c/col.cpp>.
- **Unsigned math:** an export `ULong(a, b, op)` doing the op in C `unsigned int` (wraps like C).
- **`#pragma EXPORT` makes the import .lib unusable for C/C++ clients** (they look for `_F@8`); use a
  `.def` file if C/C++ will link to the DLL too.
- **Alternative to sharing a `/MD` CRT:** add an export that takes a path and does the `fopen` inside
  the DLL that uses the `FILE*`.
- **`CallByName` runs the method twice** when you try `Set` first then retry without; fixed vs
  dynamic arrays (`Dim a(1)` vs `ReDim a(1)`) arrive differently to C (check `fFeatures`).
- **Routing module callbacks to an instance:** module level `activeObj` set before calling C; the
  callback calls a `Friend` method that raises the event.
- **printf in a ported console library:** `#define printf my_printf` in a global header; forward to the callback.
- **No-subclass IPC:** child gets a TextBox hwnd on its command line, sets the clipboard, posts
  `WM_PASTE`; parent's `Change` event fires (clobbers the clipboard).
- **`[VBCompiler] C2Switches=-FAs -Fa"dir\"`** produces assembly listings of VB's native code.
- **Machine code without a DLL:** `CallWindowProcA` with `ByRef code As Any`; first used arg at
  `[ebp+0Ch]`, end with `retn 10h`; copy into `VirtualAlloc(PAGE_EXECUTE_READWRITE)` memory (DEP).
- **C# in-process:** binary data as `VarPtr` + length / `Marshal.Copy`; return via
  `AllocHGlobal` + `CopyMemory`; callbacks via `AddressOf` + `CallWindowProc` from C#.

**C debug output into a VB window:** `WM_COPYDATA` to a VB form found by class name
(`ThunderFormDC` in the IDE, `ThunderRT6FormDC` / `ThunderRT6Form` compiled).

---

## 11. Agent workflow for a C + VB change

1. Write C. Build x86 `/MT` (or CRT-free, §1). `dumpbin /exports` and check every name.
2. Smoke-call one export from 32 bit PowerShell.
3. Write the `Declare`s from the tables above. For each string argument decide: ANSI Declare,
   StrPtr/VarPtr, or Variant. For each `BOOL`, `As Long`. For each struct, `pack(4)`.
4. Console `Sub Main` harness (`LinkSwitches=/SUBSYSTEM:CONSOLE`), DLL next to the exe,
   `vbmake.ps1`, run, assert on stdout. Copy the pattern in `c_dll_harness/modDllTest.bas`.
5. Leak check anything that allocates: 200,000 calls in a loop, compare private bytes
   (`GetProcessMemoryInfo`) before and after against a deliberate leak as the control. Flat = good.
   **(measured:** control leaking one BSTR per call: +18,280 KB. Every recipe in this file: +0 KB.**)**
6. End the harness output with a `DONE` line and assert on it. A crash in C exits with code 0.
7. Rebuild C: make sure no process (IDE, harness) still holds the DLL.
