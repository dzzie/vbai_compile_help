VERSION 5.00
Begin VB.Form frmTest
   Caption         =   "test"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4000
   LinkTopic       =   "Form1"
   ScaleHeight     =   3000
   ScaleWidth      =   4000
End
Attribute VB_Name = "frmTest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Headless FORM harness. Do the work in Form_Load, write a file, End (so no
' window ever shows). Use this - not a .bas - to test a class that exposes a
' Public Event, because only a Form/Class module can host WithEvents.
'
' Build + run:
'   VB6.EXE /make minimal_form.vbp /out err.txt /outdir .
'   testform.exe
'   type %TEMP%\vbtest_out.txt
'
' WithEvents example (uncomment and supply the class in the .vbp):
' Private WithEvents obj As CSomething
' Private Sub obj_Progress(ByVal n As Long)
'     ' event fires here
' End Sub

Private Sub Form_Load()
    Dim out As String
    On Error GoTo EH

    ' ------------------------------------------------------------------
    ' exercise your code here (e.g. Set obj = New CSomething : obj.Run)
    out = out & "loaded ok" & vbCrLf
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
    End
End Sub
