Attribute VB_Name = "modSelfReg"
Option Explicit
'--------------------------------------------------------------------
' Self-registering startup for VB6 apps (see ..\self_register_startup.md)
' Technique: sandsprite.com/blogs/index.php?uid=11&pid=328
'
' Set Project -> Properties -> Startup Object = Sub Main. Sub Main runs
' before any form loads, so we can register our ActiveX DLLs / OCXs from
' App.Path before VB tries to create them (an unregistered OCX on a form
' kills the app the moment the form is shown).
'
' Edit the CONFIG block in Main, rename StartForm, done. Everything is
' self-contained here (no references needed beyond stdole2).
'
' Registration order of attempts:
'   1. in-process DllRegisterServer (LoadLibrary + DispCallFunc) - no
'      regsvr32 needed; succeeds when we are already admin/elevated
'   2. not admin -> regsvr32 /s via ShellExecuteEx "runas" (UAC prompt),
'      waited on, exit code checked. We are a 32-bit process, so plain
'      "regsvr32" is the SysWOW64 one: right for VB6 (x86) COM servers.
'
' Switches:  /check  log dependency status and exit
'            /register  force re-register every dependency, log, exit
' Log: App.Path\startup.log (only written when something happens)
'--------------------------------------------------------------------

Private Const HKEY_CLASSES_ROOT As Long = &H80000000
Private Const KEY_READ As Long = &H20019
Private Const SEE_MASK_NOCLOSEPROCESS As Long = &H40
Private Const INFINITE As Long = -1
Private Const CC_STDCALL As Long = 4

Private Type SHELLEXECUTEINFO
    cbSize As Long
    fMask As Long
    hwnd As Long
    lpVerb As String
    lpFile As String
    lpParameters As String
    lpDirectory As String
    nShow As Long
    hInstApp As Long
    lpIDList As Long
    lpClass As String
    hkeyClass As Long
    dwHotKey As Long
    hIcon As Long
    hProcess As Long
End Type

Private Declare Function LoadLibrary Lib "kernel32" Alias "LoadLibraryA" (ByVal lpLibFileName As String) As Long
Private Declare Function FreeLibrary Lib "kernel32" (ByVal hLibModule As Long) As Long
Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As Long, ByVal dwMilliseconds As Long) As Long
Private Declare Function GetExitCodeProcess Lib "kernel32" (ByVal hProcess As Long, lpExitCode As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Private Declare Function ShellExecuteEx Lib "shell32" Alias "ShellExecuteExA" (sei As SHELLEXECUTEINFO) As Long
Private Declare Function IsUserAnAdmin Lib "shell32" () As Long
Private Declare Function DispCallFunc Lib "oleaut32" (ByVal pvInstance As Long, ByVal oVft As Long, _
    ByVal cc As Long, ByVal vtReturn As Integer, ByVal cActuals As Long, ByVal prgvt As Long, _
    ByVal prgpvarg As Long, pvargResult As Variant) As Long
Private Declare Function RegOpenKeyEx Lib "advapi32" Alias "RegOpenKeyExA" (ByVal hKey As Long, _
    ByVal lpSubKey As String, ByVal ulOptions As Long, ByVal samDesired As Long, phkResult As Long) As Long
Private Declare Function RegQueryValueEx Lib "advapi32" Alias "RegQueryValueExA" (ByVal hKey As Long, _
    ByVal lpValueName As String, ByVal lpReserved As Long, lpType As Long, ByVal lpData As String, lpcbData As Long) As Long
Private Declare Function RegCloseKey Lib "advapi32" (ByVal hKey As Long) As Long

Private mPreloaded As Collection      ' module handles of preloaded plain DLLs (kept for process life)
Private mAllOk As Boolean
Private mForce As Boolean

Public Sub Main()
    Dim cmd As String
    cmd = LCase$(Command$)
    mForce = (InStr(cmd, "/register") > 0)
    mAllOk = True
    Set mPreloaded = New Collection

    '==================== CONFIG ====================
    ' Plain (non-COM) DLLs your code or your COM DLLs Declare: pin the
    ' App.Path copy by loading it first, by full path.
    PreloadDll "sqlite3_vb6.dll"

    ' ActiveX DLL / EXE-less COM server: file in App.Path + a creatable ProgID
    ' (ProgID = ProjectName.ClassName of the server project).
    EnsureComServer "sqlite4vb.dll", "SqlLite4VB.cSQLite"

    ' OCX: test by typelib (an OCX's controls usually cannot be CreateObject'ed).
    ' GUID and major.minor are in your .vbp's Object= line.
    EnsureTypeLib "mscomctl.ocx", "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}", "2.0"
    '================================================

    If mForce Or InStr(cmd, "/check") > 0 Then
        LogLine IIf(mForce, "/register", "/check") & " done, all ok=" & mAllOk
        End
    End If

    If Not mAllOk Then
        MsgBox "A required component is not registered and could not be registered." & vbCrLf & _
               "Run this program once as administrator. Details are in startup.log.", _
               vbCritical, App.Title
        End
    End If

    StartForm
End Sub

Private Sub StartForm()
    Form1.Show                          ' <-- your main form
End Sub

'--- checks ---------------------------------------------------------

Public Sub PreloadDll(ByVal fileName As String)
    Dim h As Long
    If Not FileExists(AppFile(fileName)) Then
        LogLine "warning: " & AppFile(fileName) & " missing; relying on the DLL search path"
        Exit Sub
    End If
    h = LoadLibrary(AppFile(fileName))
    If h = 0 Then
        LogLine "LoadLibrary failed for " & AppFile(fileName) & " (err " & Err.LastDllError & ")"
    Else
        mPreloaded.Add h
    End If
End Sub

' Late-bound create test: proves registered + file present + its deps load.
Public Function CanCreate(ByVal progId As String) As Boolean
    Dim o As Object
    On Error GoTo nope
    Set o = CreateObject(progId)
    CanCreate = True
    Set o = Nothing
    Exit Function
nope:
    Err.Clear
End Function

Public Sub EnsureComServer(ByVal fileName As String, ByVal progId As String)
    Dim r As String
    If CanCreate(progId) And Not mForce Then
        LogIfChecking progId & " OK"
        Exit Sub
    End If
    r = RegisterServer(AppFile(fileName))
    If CanCreate(progId) Then
        LogLine fileName & ": " & r & " -> " & progId & " OK"
    Else
        LogLine fileName & ": " & r & " -> " & progId & " STILL NOT CREATABLE"
        mAllOk = False
    End If
End Sub

Public Sub EnsureTypeLib(ByVal fileName As String, ByVal tlbGuid As String, ByVal ver As String)
    Dim p As String, r As String
    p = TypeLibPath(tlbGuid, ver)
    If Len(p) > 0 And FileExists(p) And Not mForce Then
        LogIfChecking fileName & " OK (" & p & ")"
        Exit Sub
    End If
    If Not FileExists(AppFile(fileName)) Then
        If Len(p) > 0 And FileExists(p) Then Exit Sub      ' forced, but nothing local to register: fine
        LogLine fileName & " not registered (" & p & ") and no copy in " & App.Path
        mAllOk = False
        Exit Sub
    End If
    r = RegisterServer(AppFile(fileName))
    p = TypeLibPath(tlbGuid, ver)
    If Len(p) > 0 And FileExists(p) Then
        LogLine fileName & ": " & r & " -> typelib OK (" & p & ")"
    Else
        LogLine fileName & ": " & r & " -> typelib STILL MISSING"
        mAllOk = False
    End If
End Sub

Private Function TypeLibPath(ByVal tlbGuid As String, ByVal ver As String) As String
    TypeLibPath = RegDefault(HKEY_CLASSES_ROOT, "TypeLib\" & tlbGuid & "\" & ver & "\0\win32")
End Function

'--- registration ---------------------------------------------------

Public Function RegisterServer(ByVal path As String) As String
    Dim hr As Long, code As Long
    If Not FileExists(path) Then
        RegisterServer = "missing file " & path
        Exit Function
    End If
    hr = CallDllRegisterServer(path)
    If hr = 0 Then
        RegisterServer = "DllRegisterServer OK"
        Exit Function
    End If
    RegisterServer = "DllRegisterServer hr=0x" & Hex$(hr)
    If IsUserAnAdmin() <> 0 Then Exit Function           ' already admin: elevating will not help
    code = RunElevatedWait("regsvr32.exe", "/s """ & path & """")
    RegisterServer = RegisterServer & "; elevated regsvr32 exit=" & code
End Function

' LoadLibrary + GetProcAddress + DispCallFunc: call a no-arg stdcall
' export that returns an HRESULT, without a hard-coded Declare.
Private Function CallDllRegisterServer(ByVal path As String) As Long
    Dim hMod As Long, pfn As Long, ret As Variant, hr As Long
    hMod = LoadLibrary(path)
    If hMod = 0 Then
        CallDllRegisterServer = &H80070000 Or (Err.LastDllError And &HFFFF&)   ' HRESULT_FROM_WIN32
        Exit Function
    End If
    pfn = GetProcAddress(hMod, "DllRegisterServer")
    If pfn = 0 Then
        CallDllRegisterServer = &H80070000 Or (Err.LastDllError And &HFFFF&)
    Else
        hr = DispCallFunc(0, pfn, CC_STDCALL, vbLong, 0, 0, 0, ret)
        If hr = 0 Then CallDllRegisterServer = CLng(ret) Else CallDllRegisterServer = hr
    End If
    FreeLibrary hMod
End Function

' Returns the exit code, or -1 if the launch failed / UAC was cancelled.
Private Function RunElevatedWait(ByVal exe As String, ByVal args As String) As Long
    Dim sei As SHELLEXECUTEINFO, code As Long
    sei.cbSize = Len(sei)
    sei.fMask = SEE_MASK_NOCLOSEPROCESS
    sei.lpVerb = "runas"
    sei.lpFile = exe
    sei.lpParameters = args
    sei.nShow = 0                                       ' SW_HIDE
    If ShellExecuteEx(sei) = 0 Or sei.hProcess = 0 Then
        RunElevatedWait = -1
        LogLine "elevated launch failed or was cancelled (err " & Err.LastDllError & ")"
        Exit Function
    End If
    WaitForSingleObject sei.hProcess, INFINITE
    GetExitCodeProcess sei.hProcess, code
    CloseHandle sei.hProcess
    RunElevatedWait = code
End Function

'--- helpers --------------------------------------------------------

Private Function AppFile(ByVal name As String) As String
    If Right$(App.Path, 1) = "\" Then AppFile = App.Path & name Else AppFile = App.Path & "\" & name
End Function

Private Function FileExists(ByVal path As String) As Boolean
    On Error GoTo nope
    If Len(path) = 0 Then Exit Function
    FileExists = (GetAttr(path) And vbDirectory) = 0
    Exit Function
nope:
End Function

Private Function RegDefault(ByVal root As Long, ByVal subKey As String) As String
    Dim hKey As Long, buf As String, cb As Long, typ As Long
    If RegOpenKeyEx(root, subKey, 0, KEY_READ, hKey) <> 0 Then Exit Function
    buf = String$(1024, vbNullChar)
    cb = Len(buf)
    If RegQueryValueEx(hKey, vbNullString, 0, typ, buf, cb) = 0 Then
        If cb > 0 Then RegDefault = Left$(buf, InStr(buf, vbNullChar) - 1)
    End If
    RegCloseKey hKey
End Function

Private Sub LogIfChecking(ByVal s As String)
    If InStr(LCase$(Command$), "/check") > 0 Then LogLine s
End Sub

Private Sub LogLine(ByVal s As String)
    On Error Resume Next
    Dim f As Integer
    f = FreeFile
    Open AppFile("startup.log") For Append As #f
    Print #f, Format$(Now, "yyyy-mm-dd hh:nn:ss") & "  " & s
    Close #f
End Sub
