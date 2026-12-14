# Gotcha: VB6 source must be CRLF + ANSI (no BOM)

**This is the #1 time-sink for AI agents editing VB6.** Any `.bas`, `.cls`, `.frm`, or `.vbp` you
write must be **CRLF** line endings and **ANSI / Windows-1252** encoding with **no BOM**. Most
non-Windows tooling defaults to LF and/or UTF-8, which VB6 refuses to load.

## The failure signature

```
'C:\...\Something.cls' could not be loaded
```

Generic, gives no reason. It is *almost always* line endings/encoding — not your code. It can also
masquerade as a spurious "Syntax error." Suspect this FIRST whenever a file won't load or a
just-written file throws an odd compile error.

## The fix — normalize every file you write, before compiling

PowerShell:
```powershell
# decode: UTF-8 if it has a BOM or is valid UTF-8, else treat as 1252 (don't mangle existing ANSI)
$b = [IO.File]::ReadAllBytes($f)
$u8 = New-Object Text.UTF8Encoding($false, $true)   # throws on invalid UTF-8
try   { $t = $u8.GetString($b); if ($t.Length -and $t[0] -eq [char]0xFEFF) { $t = $t.Substring(1) } }
catch { $t = [Text.Encoding]::GetEncoding(1252).GetString($b) }
$t = $t -replace "`r`n","`n" -replace "`n","`r`n"                          # any -> CRLF
[IO.File]::WriteAllText($f, $t, [Text.Encoding]::GetEncoding(1252))        # ANSI, no BOM
```

Plain `ReadAllText` decodes as UTF-8 and will corrupt existing ANSI accented characters; the
version above doesn't. `tools/vbmake.ps1` runs this on every file in the .vbp before compiling.

Verify:
```powershell
$b=[IO.File]::ReadAllBytes($f); "CR=$(($b|?{$_ -eq 13}).Count) LF=$(($b|?{$_ -eq 10}).Count)"  # equal => CRLF
```

## Notes

- The VB6 IDE rewrites files in canonical CRLF/ANSI when it saves, so files the IDE has touched are
  fine. Files you edit *externally* are not — re-normalize after every external edit.
- If you edit a file on disk while the project is open in the IDE, let the IDE reload it (it may
  prompt "file changed, reload?" — say yes; if not, close without saving and reopen).
- Non-ASCII content (é, Unicode paths) in source is rare; 1252 covers the usual case. If you truly
  need Unicode string literals, that's a separate concern (store/handle as UTF-8 at runtime, not in
  the source text).
