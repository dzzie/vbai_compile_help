Attribute VB_Name = "modRotTypeName"
Option Explicit
'--------------------------------------------------------------------
' Proves what CRemotelyScriptable.makeAllPublic does to the WHOLE host
' project (see ../ROT_HOST_NOTES.md). Console exe; prints PASS/FAIL.
'--------------------------------------------------------------------
Private Declare Function GetStdHandle Lib "kernel32" (ByVal nStdHandle As Long) As Long
Private Declare Function WriteFileK Lib "kernel32" Alias "WriteFile" (ByVal hFile As Long, lpBuffer As Any, ByVal nBytes As Long, lpWritten As Long, ByVal lpOverlapped As Long) As Long
Private nPass As Long, nFail As Long

Private Sub outln(ByVal s As String)
    Dim b() As Byte, w As Long
    s = s & vbCrLf
    b = StrConv(s, vbFromUnicode)
    WriteFileK GetStdHandle(-11&), b(0), UBound(b) + 1, w, 0&
End Sub

Private Sub Chk(ByVal what As String, ByVal got As String, ByVal want As String)
    If got = want Then
        nPass = nPass + 1
        outln "PASS " & what & " = [" & got & "]"
    Else
        nFail = nFail + 1
        outln "FAIL " & what & " got[" & got & "] want[" & want & "]"
    End If
End Sub

' CRemotelyScriptable calls this; its host must provide it. TypeOf keeps
' working after the patch, TypeName does not.
Public Function SafeTypeName(o) As String
    If TypeOf o Is CFoo Then
        SafeTypeName = "CFoo"
    ElseIf TypeOf o Is CRemotelyScriptable Then
        SafeTypeName = "CRemotelyScriptable"
    Else
        SafeTypeName = TypeName(o)
    End If
End Function

Public Sub Main()
    Dim rot As CRemotelyScriptable, early As CFoo, late As CFoo, n As Long, ec As Long, ok As Boolean
    Dim moniker As String
    On Error GoTo EH
    moniker = "vbai.RotTypeNameTest." & App.ThreadID

    Set rot = New CRemotelyScriptable
    Set early = New CFoo

    outln "--- before makeAllPublic"
    Chk "TypeName(New CFoo)", TypeName(early), "CFoo"
    Chk "TypeName(rot)", TypeName(rot), "CRemotelyScriptable"
    ec = 0
    ok = rot.RegisterObj(early, moniker, , ec)
    Chk "RegisterObj(private class instance) ok/errCode/hr", ok & "/" & ec & "/0x" & Hex$(rot.LastHResult), "False/3/0x800A0062"

    outln "--- makeAllPublic"
    n = rot.makeAllPublic(early)
    outln "INFO classes patched = " & n
    Chk "second makeAllPublic patches nothing", CStr(rot.makeAllPublic(early)), "0"

    outln "--- after makeAllPublic"
    Set late = New CFoo
    Chk "TypeName(instance created AFTER patch)", TypeName(late), "Object"
    Chk "TypeName(instance created BEFORE patch, flag is read live)", TypeName(early), "Object"
    Chk "TypeName(New CRemotelyScriptable)", TypeName(New CRemotelyScriptable), "Object"
    Chk "TypeOf late Is CFoo", CStr(TypeOf late Is CFoo), "True"
    Chk "SafeTypeName(late)", SafeTypeName(late), "CFoo"
    Chk "late.Ping still works", late.Ping(), "pong"
    Chk "Select Case TypeName dispatch", DispatchByTypeName(late), "fell through to Case Else"

    ec = 0
    ok = rot.RegisterObj(early, moniker, , ec)
    Chk "RegisterObj(pre-patch instance) still fails", ok & "/" & ec, "False/3"
    ec = 0
    ok = rot.RegisterObj(late, moniker, , ec)
    Chk "RegisterObj(post-patch instance)", ok & "/" & ec, "True/0"
    Chk "RemoveObj", CStr(rot.RemoveObj(moniker)), "True"

    outln "RESULT pass=" & nPass & " fail=" & nFail
    Exit Sub
EH:
    outln "RESULT=CRASH " & Err.Number & " " & Err.Description
End Sub

' the kind of code that silently breaks app-wide once the patch runs
Private Function DispatchByTypeName(o As Object) As String
    Select Case TypeName(o)
        Case "CFoo": DispatchByTypeName = "matched CFoo"
        Case Else: DispatchByTypeName = "fell through to Case Else"
    End Select
End Function
