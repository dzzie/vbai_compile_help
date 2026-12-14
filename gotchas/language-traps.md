# Gotcha: VB6 language traps that look fine and aren't

These all compile clean and read correctly to anyone used to C, C#, JS or Python. Every result
below was **verified** by compiling and running `language_traps_harness/` (traps.vbp + modTraps.bas;
its output is in `expected_output.txt`). Rebuild it any time you doubt one:

```
powershell -ExecutionPolicy Bypass -File ..\tools\vbmake.ps1 language_traps_harness\traps.vbp language_traps_harness
language_traps_harness\traps.exe   ->  writes traps_out.txt next to the exe
```

---

## 1. `IIf` always evaluates BOTH sides

`IIf` is an ordinary function, not an operator. Both result arguments are evaluated before it is
called.

```vb
v = IIf(True, 1, Side())                     ' Side() still runs (verified: 1 call)
s = IIf(o Is Nothing, "none", o.Count)       ' error 91 when o Is Nothing
```

Never use `IIf` to guard a null object, an array bound, a divide by zero, or a call with side
effects or real cost. It also returns a Variant. Use a real `If`.

## 2. `And` / `Or` do NOT short circuit

VB6 has no `AndAlso`/`OrElse`. Every operand is evaluated.

```vb
If Not o Is Nothing And o.Count > 0 Then     ' error 91 when o Is Nothing
If o Is Nothing Or o.Count = 0 Then          ' error 91 when o Is Nothing
```

Fix: nest the test, or use `Select Case True`, which **does** stop at the first matching Case
(verified):

```vb
If Not o Is Nothing Then
    If o.Count > 0 Then ...
End If

Select Case True
    Case o Is Nothing:   ...                 ' taken, o.Count never evaluated
    Case o.Count > 0:    ...
End Select
```

## 3. `And` / `Or` / `Not` are BITWISE

Boolean `True` is -1 (all bits set), so logic works on real Booleans. Hand it plain numbers and
you get bit math:

```vb
If InStr(s, "a") And InStr(s, "b") Then      ' 1 And 2 = 0  -> False, though both were found
If Not InStr("abc", "b") Then                ' Not 2 = -3   -> True, though it WAS found
x = 1: If x = True Then                      ' False: True is -1, not 1
```

Compare explicitly: `If InStr(s, "a") > 0 And InStr(s, "b") > 0`, `If InStr(..) = 0`.

## 4. `On Error Resume Next` + an error inside a condition = the TRUE branch runs

The worst of the bunch. When the condition itself raises, "resume next" continues at the next
statement, which is the body of the If. Verified for block `If`, one-line `If ... Else`, and
`Do While`:

```vb
On Error Resume Next
If o.Count > 0 Then          ' o Is Nothing -> error 91 ...
    DeleteEverything         ' ... and this RUNS
Else
    ' never reached
End If
```

Keep `Resume Next` scopes tiny (one risky statement, then `On Error GoTo 0` or check `Err.Number`
right away), and never let a condition run under it.

## 5. `Dim a, b As Long` only types the LAST name

`a` is a Variant (verified: `TypeName(a) = "Empty"`). Write `Dim a As Long, b As Long`.

## 6. Integer math overflows before it reaches your Long

Numeric literals that fit in an Integer ARE Integers, so the math is 16-bit:

```vb
Dim x As Long
x = 300 * 200        ' error 6 Overflow, even though x is a Long
x = 300& * 200       ' 60000
```

Same family: `&HFFFF` is **-1** and `&H8000` is **-32768** (Integer literals). Write `&HFFFF&`
(65535) when you mean the unsigned value. (On a *string*, `CLng("&hFFFF")` is 65535.)

## 7. Rounding is banker's, and Int <> Fix for negatives

`CLng(2.5) = 2`, `CLng(3.5) = 4`, `CInt(0.5) = 0` (round half to even). `Int(-2.5) = -3`,
`Fix(-2.5) = -2`. If you need "round half up", write it yourself.

## 8. Parentheses around an argument make it ByVal

Arguments are `ByRef` by default, but wrapping one in parentheses turns it into an expression and
passes a temp copy:

```vb
Sub Bump(n As Long): n = n + 1: End Sub
x = 1: Bump (x)        ' x is still 1  (the space is a hint: those parens are an expression)
x = 1: Bump x          ' 2
x = 1: Call Bump(x)    ' 2
```

Related: `Bump (a, b)` is a syntax error. Without `Call`, a Sub takes no parentheses. And a class
`Public` member passed ByRef is also silently a copy; see `class-public-member-is-a-property.md`.

## 9. A `Dim` inside a loop is not re-initialized

`Dim` is procedure scoped. A variable declared inside a `For` body keeps its value across passes
(verified: appending "x" three times gave "xxx"). Reset it yourself at the top of the loop. Same
root cause as `dim-as-new-in-loop.md`.

## 10. Smaller ones that still bite

- **Collection keys are case insensitive**: adding "Key" then "key" raises 457 (duplicate key).
  Keys must be strings; `c(5)` is the 5th item, `c("5")` is the key "5".
- **`UBound` of an unallocated dynamic array** raises error 9. Track a count, or trap it (the
  classic `push()` helper does exactly that).
- **`Trim$` only strips spaces**: tabs and CR/LF survive (`Len(Trim$(vbTab & "a" & vbTab)) = 3`).
- **`Val` stops at the first char it can't parse**: `Val("1,000") = 1`, `Val("12abc") = 12`, but
  `Val("&H10") = 16`.
- **`Timer` is seconds since midnight**: a benchmark that crosses midnight goes negative. Time
  with `QueryPerformanceCounter` or `GetTickCount`.
- **Comparing objects**: use `Is` (`o Is Nothing`). `o = Nothing` is a compile error, and `o1 = o2`
  compares their default properties, not the objects.
- **`TypeName` is not a stable identity check.** Once a ROT host calls `makeAllPublic`, `TypeName`
  returns `"Object"` for every class in the project (verified: `../ui_driving/ROT_HOST_NOTES.md`).
  Test identity with `TypeOf x Is CFoo`, which always works.
- **Forgetting `Set`**: `x = someObject` assigns the object's *default property* (a TextBox's Text,
  for instance), or fails. Objects always take `Set`.
