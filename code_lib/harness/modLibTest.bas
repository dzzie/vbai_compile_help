Attribute VB_Name = "modLibTest"
Option Explicit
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

Public Sub Main()
    Dim stage As String
    On Error GoTo EH

    stage = "CCmdLine"
    Dim cl As CCmdLine
    Set cl = New CCmdLine
    cl.LoadArgs "/in c:\a.txt -Verbose -name 'two words' loose"
    Chk "cmdline /in", cl.GetArg("in"), "c:\a.txt"
    Chk "cmdline verbose exists", CStr(cl.ArgExists("verbose")), "True"
    Chk "cmdline -name quoted", cl.GetArg("name"), "two words"
    Chk "cmdline count", CStr(cl.args.Count), "4"

    stage = "CFileSystem2"
    Dim fso As CFileSystem2, d As String, f As String, files() As String
    Set fso = New CFileSystem2
    d = Environ$("TEMP") & "\vbai_libtest"
    If fso.FolderExists(d) Then fso.DeleteFolder d
    Chk "fs CreateFolder", CStr(fso.CreateFolder(d)), "True"
    f = d & "\hello.txt"
    fso.WriteFile f, "abc"
    Chk "fs FileExists", CStr(fso.FileExists(f)), "True"
    Chk "fs ReadFile (WriteFile adds CRLF)", Replace(fso.ReadFile(f), vbCrLf, "<CRLF>"), "abc<CRLF>"
    Chk "fs GetExtension", fso.GetExtension(f), ".txt"
    Chk "fs GetBaseName", fso.GetBaseName(f), "hello"
    Chk "fs FileNameFromPath", fso.FileNameFromPath(f), "hello.txt"
    Chk "fs GetParentFolder", fso.GetParentFolder(f), d
    files = fso.GetFolderFiles(d)
    Chk "fs GetFolderFiles", CStr(UBound(files) + 1) & ":" & files(0), "1:" & f
    Chk "fs DeleteFolder", CStr(fso.DeleteFolder(d)), "True"
    Chk "fs gone", CStr(fso.FolderExists(d)), "False"

    stage = "CCmdOutput"
    Dim co As CCmdOutput
    Set co = New CCmdOutput
    Chk "cmdout run", CStr(co.GetCommandOutput(, "cmd.exe /c echo hello_out& exit 3")), "True"
    Chk "cmdout result", Trim$(Replace(co.result, vbCrLf, "")), "hello_out"
    Chk "cmdout exitCode", CStr(co.exitCode), "3"
    co.CfgOpts True, 2
    co.GetCommandOutput , "cmd.exe /c ping -n 6 127.0.0.1 >nul"
    outln "INFO cmdout maxExecSecs=2 on a ~5s command: exitCode=" & co.exitCode

    stage = "ModElevate"
    outln "INFO IsVistaPlus=" & IsVistaPlus() & " IsUserAnAdministrator=" & IsUserAnAdministrator() & _
          " IsProcessElevated=" & IsProcessElevated()

    stage = "clsCmnDlg"
    Dim dlg As clsCmnDlg
    Set dlg = New clsCmnDlg
    Chk "cmndlg created", TypeName(dlg), "clsCmnDlg"

    stage = "modRunAsTIPoll"
    Chk "tipoll linked", CStr(IsProcessStillRunning(0)), "False"

    outln "RESULT pass=" & nPass & " fail=" & nFail
    Exit Sub
EH:
    outln "RESULT=CRASH at " & stage & ": " & Err.Number & " " & Err.Description
End Sub
