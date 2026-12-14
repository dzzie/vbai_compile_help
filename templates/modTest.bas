Attribute VB_Name = "modTest"
Option Explicit

' Headless VB6 logic harness. Build + run:
'   VB6.EXE /make minimal_submain.vbp /out err.txt /outdir .
'   test.exe
'   type %TEMP%\vbtest_out.txt
' (or just: powershell -File ..\tools\vbmake.ps1 minimal_submain.vbp .)
'
' Add the files under test to minimal_submain.vbp (Module=/Class=) and drive
' them below. Keep it pure-code (only stdole2) so it compiles non-elevated.

Public gLog As Boolean

Public Sub Main()
    Dim out As String
    On Error GoTo EH

    gLog = True
    L "Main start"

    ' ------------------------------------------------------------------
    ' exercise your code here; append observations to `out`
    Dim a As Long, b As Long
    a = 40: b = 2
    out = out & "a+b=" & CStr(a + b) & vbCrLf
    ' ------------------------------------------------------------------

    out = out & "RESULT=OK" & vbCrLf
    GoTo done
EH:
    out = out & "ERROR " & CStr(Err.Number) & ": " & Err.Description & vbCrLf & "RESULT=FAIL" & vbCrLf
done:
    Dim f As Integer
    f = FreeFile
    Open Environ$("TEMP") & "\vbtest_out.txt" For Output As f
    Print #f, out
    Close f
End Sub

' toggleable file logger (rule 6): set gLog=True while chasing, off otherwise
Public Sub L(ByVal s As String)
    If Not gLog Then Exit Sub
    Dim f As Integer
    f = FreeFile
    Open Environ$("TEMP") & "\vbtest_debug.log" For Append As f
    Print #f, Format$(Now, "hh:nn:ss") & "  " & s
    Close f
End Sub
