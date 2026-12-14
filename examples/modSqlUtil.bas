Attribute VB_Name = "modSqlUtil"
Option Explicit
'-------------------------------------------------------------------------
' UTF-8 helpers for the wqweto/vbsqlite (mdSqlite.bas) binding layer.
' SQLite wants UTF-8; VB6 strings are UTF-16, so we convert at the boundary.
'-------------------------------------------------------------------------

Private Const CP_UTF8 As Long = 65001

Private Declare Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpMultiByteStr As Long, ByVal cbMultiByte As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long) As Long
Private Declare Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long, lpMultiByteStr As Any, ByVal cbMultiByte As Long, ByVal lpDefaultChar As Long, ByVal lpUsedDefaultChar As Long) As Long
Private Declare Function lstrlenA Lib "kernel32" (ByVal lpString As Long) As Long
Private Declare Function LoadLibrary Lib "kernel32" Alias "LoadLibraryA" (ByVal lpLibFileName As String) As Long
Private Declare Function FreeLibrary Lib "kernel32" (ByVal hLibModule As Long) As Long
Private Declare Function GetModuleHandle Lib "kernel32" Alias "GetModuleHandleA" (ByVal lpModuleName As String) As Long

Private hLib As Long

Function InitSqlLiteDll() As Long
    If hLib <> 0 Then
        InitSqlLiteDll = hLib
        Exit Function
    End If
    
    Dim p As String
    p = app.path & "\debug_sqlite3.dll"
    If fso.FileExists(p) Then hLib = LoadLibrary(p)
    
    If hLib = 0 Then
        p = app.path & "\..\debug_sqlite3.dll"
        If fso.FileExists(p) Then hLib = LoadLibrary(p)
    End If
    
    InitSqlLiteDll = hLib
    
End Function

Sub FreeSqlLiteDll()
    If hLib <> 0 Then FreeLibrary hLib
    If GetModuleHandle("debug_sqlite3.dll") = 0 Then hLib = 0
End Sub

' UTF-8 bytes b(0..cb-1) -> VB string. Used by the log line reader.
Public Function Utf8BytesToStr(ByRef b() As Byte, ByVal cb As Long) As String
    Dim cch As Long, s As String
    If cb <= 0 Then Exit Function
    cch = MultiByteToWideChar(CP_UTF8, 0, VarPtr(b(0)), cb, ByVal 0&, 0)
    If cch <= 0 Then Exit Function
    s = String$(cch, vbNullChar)
    MultiByteToWideChar CP_UTF8, 0, VarPtr(b(0)), cb, StrPtr(s), cch
    Utf8BytesToStr = s
End Function

' VB (UTF-16) string -> null-terminated UTF-8 byte array.
' Returned array is always at least 1 byte; last byte is the 0 terminator.
' Byte length of the text (excluding terminator) == UBound of the array.
Public Function SqlToUtf8(ByVal s As String) As Byte()
    Dim b() As Byte, n As Long, cch As Long
    cch = Len(s)
    If cch = 0 Then
        ReDim b(0 To 0)          ' just the null terminator
        SqlToUtf8 = b
        Exit Function
    End If
    n = WideCharToMultiByte(CP_UTF8, 0, StrPtr(s), cch, ByVal 0&, 0, 0, 0)
    ReDim b(0 To n)              ' extra trailing byte stays 0 = terminator
    WideCharToMultiByte CP_UTF8, 0, StrPtr(s), cch, b(0), n, 0, 0
    SqlToUtf8 = b
End Function

' Pointer to null-terminated UTF-8 bytes -> VB string.
Public Function SqlUtf8PtrToStr(ByVal lpUtf8 As Long) As String
    Dim cb As Long, cch As Long, s As String
    If lpUtf8 = 0 Then Exit Function
    cb = lstrlenA(lpUtf8)
    If cb = 0 Then Exit Function
    cch = MultiByteToWideChar(CP_UTF8, 0, lpUtf8, cb, ByVal 0&, 0)
    s = String$(cch, vbNullChar)
    MultiByteToWideChar CP_UTF8, 0, lpUtf8, cb, StrPtr(s), cch
    SqlUtf8PtrToStr = s
End Function
