# Gotcha: Declare / C DLL traps that compile clean and fail at runtime

Calling your own C DLL from VB6 looks trivial, and every one of these compiles without a warning on
both sides. Full reference: `../C_DLL_integration.md`. Proof harness: `../c_dll_harness/`
(every item below was measured; output in `expected_output.txt`).

## 1. `Boolean` is not `BOOL`
Win32 `BOOL` is a 4 byte int, TRUE = 1. VB `Boolean` is 2 bytes, True = -1. A `BOOL` declared
`As Boolean` returns 1, and `Not 1` = -2 (still true), so `If Not ok Then` runs on success.
**Declare `BOOL` as `Long` and test `<> 0`.** Only declare `As Boolean` for a C `VARIANT_BOOL`.

## 1b. A C/C++ `bool` is not a VB `Boolean` either
`bool` is 1 byte, returned in AL with leftovers in the rest of EAX. `As Boolean` reads 16 bits:
a `false` with junk above it came back as 4608, which is True (measured). Declare `As Byte`, or
return `int` from C and declare `As Long`.

## 2. C `int` is VB `Long`
VB `Integer` is 16 bit (`short`). Old type tables that say `int` = 2 bytes are from 16 bit Windows.

## 3. Forgetting `ByVal`
Declare arguments are ByRef by default, so C gets a pointer where it expected a value (or, for a
String, a `BSTR*` where it expected a `char*`). Every value argument needs `ByVal`.

## 4. A String through a Declare is converted to ANSI
`ByVal s As String` gives C a `char*` to an ANSI copy. Non-ANSI characters are lost, and not
always as `?`: Windows best-fit turned Greek Omega into `O` (measured), so damage can look like text.
Buffer sizes for C are `Len(s)`, **never `LenB(s)`** (that is twice the real ANSI buffer).
For unicode, use a Variant, `StrPtr`, or `VarPtr` (see the reference §4).

## 5. Returning a String: use `SysAllocStringByteLen`
`Declare Function F() As String` assumes the returned BSTR holds ANSI bytes and widens it.
Return `SysAllocStringByteLen(ansi, len)`. Returning `SysAllocString(L"...")` gives a string with
a null after every character and double the length (measured: `Len` 22 for an 11 char string).
It does not leak (measured), it is just wrong.

## 6. `SysAllocString` / `SysReAllocString` with a `char*`
Compiles in C, often appears to work, is wrong: they expect wide chars and scan for a two byte null.
Old samples (including Microsoft-derived ones) do this. Use `SysAllocStringByteLen` for ANSI.

## 7. Struct packing
VB UDTs use 4 byte alignment. Wrap the C struct in `#pragma pack(push, 4)` / `#pragma pack(pop)`.
Without it, a `Double` after a `Long` moves, later fields are wrong, and C writes past the end of
the struct VB passed (measured: C wrote at offset 32 of a 32 byte struct).

## 8. Output Variants and arrays leak unless you clear them
Before writing to a `VARIANT*` out parameter: `VariantClear(pv)`. Before replacing a caller's
`SAFEARRAY**`: `SafeArrayDestroy(*ppsa)` (and refuse fixed size arrays, `FADF_FIXEDSIZE`).

## 9. Wrong bitness / decorated names / missing CRT show up as runtime errors
x64 DLL → error 48. Decorated or misspelled export → error 453. DLL or its CRT dependency not found
→ error 53. In the IDE the DLL is never found next to your project unless you `LoadLibrary` it by
full path first. Check with `dumpbin /headers`, `/exports`, `/dependents` before blaming VB.

## 10. A crash in C is not a VB error
An access violation inside the DLL kills the process (and the IDE). `On Error` never sees it, and
the compiled exe exits with **code 0** (measured), so a test runner sees "success". Print a final
`DONE` line and assert on it. Save before running new C code in the IDE.

## 11. `__cdecl`
VB calls stdcall only. The IDE raises error 49. A compiled exe does not check. The args land in
the right place (x86 passes both on the stack), but compiled VB never pops them after the call, so
every call leaks its arg bytes of stack until the procedure returns. Measured: 100,000 calls in one
procedure gave correct results; 200,000 died with Err 28 "Out of stack space" after 129,420 calls
(8 bytes each = the 1 MB stack). The epilogue also pops EDI/ESI/EBX off the drifted stack, so the
caller's saved registers come back as garbage. A short test passing proves nothing. Never ship it.
