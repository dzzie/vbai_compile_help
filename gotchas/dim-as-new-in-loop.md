# Gotcha: never `Dim x As New ...` (auto-instancing), especially in a loop

In VB6, `Dim x As New CFoo` is **auto-instancing** and it bites in subtle ways. Avoid it; control
instantiation explicitly.

## Why it's bad

- **Lazy + resurrecting:** VB creates the object on first use, and *silently re-creates it* on the
  next reference after it becomes `Nothing`. So `Set x = Nothing` doesn't stick — the very next touch
  brings it back.
- **Per-access overhead:** every reference compiles to an implicit "is it Nothing? if so, create it"
  check. In a tight loop that's real cost.
- **State bleeds across iterations:** `Dim` is *procedure*-scoped, not loop-scoped. An `As New` object
  declared once is the *same* instance across loop passes, so stale state carries over when you
  expected a fresh object — a classic hard-to-spot bug.

## The right pattern

```vb
Dim x As CFoo            ' declare once, explicit type, NO New
For i = 1 To n
    Set x = New CFoo     ' genuinely fresh instance each iteration
    ' ... use x ...
Next
' Set x = Nothing        ' now actually nils it when you want
```

Rule of thumb: prefer explicit `Set x = New CFoo` everywhere over `As New`. The same lesson applies to
`As New` module/global object variables (e.g. `Public fso As New CFileSystem2`) — prefer an explicit
`Set` at a known init point.
