# Gotcha: `Mid$(s,i,1)` per character is pathologically slow

Scanning a string one character at a time with `Mid$(s, i, 1)` in a loop is a performance trap in
VB6 — **every `Mid$` call allocates a fresh 1-char BSTR**. On large strings (multi-KB JSON lines,
big buffers) that allocation churn dominates runtime.

## Proven, with numbers

A hand-rolled JSON field parser was written two ways and benchmarked importing the same logs
(linux 1320 rows / windows 1792 rows, same warm run):

```
CJS / ScriptControl (JScript) ...... 294 ms / 1370 ms
manual, per-char Mid$(s,i,1) ....... 394 ms / 3100 ms   <- SLOWER than ScriptControl
manual, byte-array indexing ........ 142 ms /  726 ms   <- ~2x CJS, ~4x the Mid$ version
```

The per-char `Mid$` version was *slower than calling out to the ScriptControl JSON engine* — the
opposite of the usual "hand-rolled must be faster" intuition. Same algorithm, byte-array rewrite,
~4× faster and byte-identical output.

## The fix — index a byte array

1. Convert to bytes **once**:
   - `b = SqlToUtf8(s)` (UTF-8; preserves Unicode; in `examples/modSqlUtil.bas`) — preferred for text that may be non-ASCII.
   - or `StrConv(s, vbFromUnicode)` (ANSI/system codepage) — fine for pure-ASCII / known-codepage data.
2. Scan with integer/byte compares — no per-char allocation. Useful byte codes:
   `34 = "`  `123 = {`  `125 = }`  `91 = [`  `93 = ]`  `58 = :`  `44 = ,`  `92 = \`  `32 = space`.
3. Decode only the sub-ranges you keep, back to a VB string (e.g. `MultiByteToWideChar` on the range).
4. Or jump between delimiters with `InStr` / `InStrB` instead of stepping one char at a time.

Reserve per-char `Mid$` for genuinely **short** strings you've already isolated (a single value), where
the allocation cost is negligible.
