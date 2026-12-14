# Gotcha: a class `Public` member is secretly a Property, not a field

In a VB6 **class module** (and Form / UserControl / PropertyPage), a `Public x As ...` member is
**not** a real variable slot. VB6 silently compiles it into hidden `Property Get`/`Let` (or `Set`)
accessors. The object's COM interface only exposes properties — there is no stable storage address
for that member.

## The bug (hard to debug)

Doing pointer/API work on a class `Public` member:

```vb
CopyMemory ByVal VarPtr(obj.pubMember), src, n     ' WRONG
someApi obj.pubMember                               ' WRONG if the API takes it ByRef
```

`VarPtr(obj.pubMember)` returns the address of a **temporary** that the property-Get copied out (a
stack/temp value), not the member itself. Writing there corrupts the temp/stack — random blow-ups,
crashes, or a silent no-op where the member never changes. The source *looks* correct, which is why
this is murder to track down.

## Pure-VB version (no crash, just silently wrong)

Same cause, quieter symptom: passing a class `Public` member `ByRef` to your *own* VB procedure.

```vb
Private Sub Bump(ByRef n As Long)
    n = n + 1
End Sub

Bump obj.Count      ' obj.Count is unchanged afterwards
```

VB passes a temp copy of the Get result; `Bump` increments the temp and the write is discarded. No
error, no crash. Same fix: copy to a local, call, assign back.

## Where it's fine

- A `Public` variable in a **standard `.bas` module** IS a real, addressable global slot — `VarPtr`
  works.
- A **`Private`** member inside a class IS a real field.
- It is specifically **`Public` members of class-type modules** that become properties.

## The fix

When you need pointer / `CopyMemory` / `ByRef`-to-`Declare`-API access to class data:

- Make the field **`Private`** (a real slot). Expose it to callers via your own `Property Get/Let` if
  needed.
- Do the pointer/API work against the **Private field** or a **local variable**:
  read via Get → local → operate → write back via Let.
- Or use a UDT / `Public` var in a `.bas`, or a local, as the API/CopyMemory target, then assign the
  result into the class property normally.

Never take `VarPtr`/`StrPtr` of, `CopyMemory` into, or pass `ByRef` to an API, any `Public` member of
a class/form/usercontrol.
