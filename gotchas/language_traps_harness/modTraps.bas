Attribute VB_Name = "modTraps"
Option Explicit
Private out As String
Private sideCount As Long

Private Sub R(ByVal name As String, ByVal v As String)
    out = out & name & " = " & v & vbCrLf
End Sub

Private Function Side() As Long
    sideCount = sideCount + 1
    Side = 99
End Function

Private Sub Bump(n As Long)
    n = n + 1
End Sub

Public Sub Main()
    Dim o As Collection, s As String, x As Long, v As Variant, i As Long
    Dim a, b As Long
    Dim c As New Collection
    Dim arr() As String

    v = IIf(True, 1, Side())
    R "IIf(True,1,Side()) Side calls", sideCount

    On Error Resume Next
    Err.Clear: s = IIf(o Is Nothing, "none", o.Count)
    R "IIf(o Is Nothing, ""none"", o.Count) err", Err.Number & " result=[" & s & "]"

    Err.Clear: s = "not run"
    If Not o Is Nothing And o.Count > 0 Then s = "body"
    R "If Not o Is Nothing And o.Count>0 err", Err.Number & " s=" & s

    Err.Clear: s = "not run"
    If o Is Nothing Or o.Count = 0 Then s = "body"
    R "If o Is Nothing Or o.Count=0 err", Err.Number & " s=" & s
    On Error GoTo 0

    s = "no"
    Select Case True
        Case o Is Nothing: s = "nothing branch, no error"
        Case o.Count > 0: s = "count branch"
    End Select
    R "Select Case True short circuits", s

    s = "False"
    If InStr("abc", "a") And InStr("abc", "b") Then s = "True"
    R "InStr(a) And InStr(b) (1 And 2)", s

    s = "False"
    If Not InStr("abc", "b") Then s = "True"
    R "Not InStr(""abc"",""b"") (Not 2)", s & "  Not 2=" & (Not 2)

    x = 1
    R "x=1: (x = True)", CStr(x = True) & "  CInt(True)=" & CInt(True)

    R "Dim a, b As Long -> TypeName(a)", TypeName(a) & " / TypeName(b)=" & TypeName(b)

    On Error Resume Next
    Err.Clear: x = 300 * 200
    R "x& = 300 * 200 err", Err.Number & " " & Err.Description
    Err.Clear: x = 300& * 200
    R "x& = 300& * 200", x & " err=" & Err.Number
    On Error GoTo 0

    R "&HFFFF / &HFFFF& / &H8000", &HFFFF & " / " & &HFFFF& & " / " & &H8000

    R "CLng(2.5) CLng(3.5) CInt(0.5)", CLng(2.5) & " " & CLng(3.5) & " " & CInt(0.5)
    R "Int(-2.5) Fix(-2.5)", Int(-2.5) & " " & Fix(-2.5)

    x = 1: Bump (x)
    R "Bump (x)  [parens]", x
    x = 1: Bump x
    R "Bump x", x
    x = 1: Call Bump(x)
    R "Call Bump(x)", x

    On Error Resume Next
    c.Add 1, "Key": Err.Clear: c.Add 2, "key"
    R "Collection keys case-insensitive (dup err)", Err.Number
    Err.Clear: i = UBound(arr)
    R "UBound(empty dynamic array) err", Err.Number
    On Error GoTo 0

    R "Len(Trim(tab & a & tab))", Len(Trim(vbTab & "a" & vbTab))
    R "Val(""1,000"") Val(""&H10"") Val(""12abc"")", Val("1,000") & " " & Val("&H10") & " " & Val("12abc")

    s = ""
    For i = 1 To 3
        Dim t As String
        t = t & "x"
    Next
    R "Dim inside loop keeps value", t

    On Error Resume Next
    s = "not run"
    If o.Count > 0 Then
        s = "block body ran"
    Else
        s = "else ran"
    End If
    R "block If, error in condition, Resume Next", s
    s = "not run"
    If o.Count > 0 Then s = "one-line body ran" Else s = "one-line else ran"
    R "one-line If/Else, error in condition", s
    s = "not run"
    Do While o.Count > 0
        s = "loop body ran": Exit Do
    Loop
    R "Do While, error in condition", s
    On Error GoTo 0

    Dim f As Integer: f = FreeFile
    Open App.Path & "\traps_out.txt" For Output As f
    Print #f, out
    Close f
End Sub
