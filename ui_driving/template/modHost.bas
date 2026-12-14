Attribute VB_Name = "modHost"
Option Explicit

Public Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Public Declare Function QueryPerformanceCounter Lib "kernel32" (lpCount As Currency) As Long
Public Declare Function QueryPerformanceFrequency Lib "kernel32" (lpFreq As Currency) As Long
Public Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Public Declare Function FindWindowEx Lib "user32" Alias "FindWindowExA" (ByVal hWndParent As Long, ByVal hWndChildAfter As Long, ByVal lpszClass As String, ByVal lpszWindow As String) As Long
Public Declare Function GetClassName Lib "user32" Alias "GetClassNameA" (ByVal hwnd As Long, ByVal lpClassName As String, ByVal nMaxCount As Long) As Long
Public Declare Function IsWindowVisible Lib "user32" (ByVal hwnd As Long) As Long
Public Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Public Const WM_CHAR = &H102
Public Const WM_KEYDOWN = &H100
Public Const WM_KEYUP = &H101

'CRemotelyScriptable calls this (its host project must provide it). After makeAllPublic
'patches the classes, VBA.TypeName() returns "Object" for them, so test with TypeOf.
Public Function SafeTypeName(o) As String
    On Error Resume Next
    If TypeOf o Is CDriver Then
        SafeTypeName = "CDriver"
    ElseIf TypeOf o Is CRemotelyScriptable Then
        SafeTypeName = "CRemotelyScriptable"
    Else
        SafeTypeName = TypeName(o)
    End If
End Function

'high res clock in ms
Public Function NowMs() As Double
    Static fq As Currency
    Dim c As Currency
    If fq = 0 Then QueryPerformanceFrequency fq
    QueryPerformanceCounter c
    NowMs = c * 1000# / fq
End Function

Public Function ClassOf(ByVal hwnd As Long) As String
    Dim b As String, n As Long
    b = String(256, 0)
    n = GetClassName(hwnd, b, 255)
    ClassOf = Left$(b, n)
End Function

'depth first search for a descendant window whose class contains clsPart.
'compiled VB class names: ThunderRT6TextBox, ThunderRT6UserControlDC, ListView20WndClass ...
'(in the IDE they are ThunderTextBox etc, hence the substring match)
'visibleOnly: skip hidden windows (eg a usercontrol with two stacked listviews)
Public Function FindDescendant(ByVal parent As Long, ByVal clsPart As String, Optional ByVal visibleOnly As Boolean = False) As Long
    Dim h As Long, r As Long
    h = FindWindowEx(parent, 0, vbNullString, vbNullString)
    Do While h <> 0
        If InStr(1, ClassOf(h), clsPart, vbTextCompare) > 0 Then
            If Not visibleOnly Or IsWindowVisible(h) <> 0 Then
                FindDescendant = h
                Exit Function
            End If
        End If
        r = FindDescendant(h, clsPart, visibleOnly)
        If r <> 0 Then
            FindDescendant = r
            Exit Function
        End If
        h = FindWindowEx(parent, h, vbNullString, vbNullString)
    Loop
End Function
