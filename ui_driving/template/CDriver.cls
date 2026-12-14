VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CDriver"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'Remote automation surface, registered in the ROT by frmHost.
'RULES (see DRIVE_UI_DEBUGGING.md):
' - only simple types in/out (String, Long, Double, Boolean). no private objects.
' - any member typed as a private object (the form, a private class) must be Friend,
'   a Public one makes the ROT Register fail with VB error 98 (hr 0x800A0062).
' - timing methods return ms from QPC measured INSIDE the app (no cross process noise).

Private m_host As frmHost

Friend Property Set host(f As frmHost)
    Set m_host = f
End Property

Friend Property Get host() As frmHost
    Set host = m_host
End Property

Function Ping() As String
    Ping = "pong pid=" & GetCurrentProcessId()
End Function

Function FormHwnd() As Long
    FormHwnd = m_host.hwnd
End Function

'---- input: drive the REAL message path, not private handlers ----

'type s into the textbox one WM_CHAR at a time (fires KeyPress/Change like a user),
'optional Enter, then pump messages until idle. returns ms
Function TypeText(ByVal s As String, Optional ByVal pressEnter As Boolean = False) As Double
    Dim t0 As Double, i As Long, h As Long
    h = FindDescendant(m_host.hwnd, "TextBox")
    If h = 0 Then TypeText = -1: Exit Function
    t0 = NowMs()
    For i = 1 To Len(s)
        SendMessage h, WM_CHAR, Asc(Mid$(s, i, 1)), 0
    Next
    If pressEnter Then SendMessage h, WM_CHAR, 13, 0
    WaitIdle 50
    TypeText = NowMs() - t0
End Function

'pump messages for ms (replace the loop condition with the component's own Busy flag if it has one)
Function WaitIdle(Optional ByVal ms As Long = 50) As Double
    Dim t0 As Double
    t0 = NowMs()
    Do
        DoEvents
        Sleep 1
    Loop While NowMs() - t0 < ms
    WaitIdle = NowMs() - t0
End Function

'---- state readers ----

Function InputText() As String
    InputText = m_host.txtInput.Text
End Function

Function ItemCount() As Long
    ItemCount = m_host.lstOut.ListCount
End Function

Function Items() As String
    Dim i As Long, r As String
    For i = 0 To m_host.lstOut.ListCount - 1
        r = r & m_host.lstOut.List(i) & vbCrLf
    Next
    Items = r
End Function

Sub Quit()
    m_host.tmrQuit.Enabled = True
End Sub
