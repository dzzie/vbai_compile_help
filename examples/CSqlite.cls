VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CSqlite"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'-------------------------------------------------------------------------
' Thin connection wrapper over wqweto/vbsqlite (mdSqlite.bas + debug_sqlite3.dll)
' Fills the gap left by cConnection/cRecordset (which have no query support).
'
' Usage:
'   Dim db As New CSqlite
'   db.OpenDb "C:\path\events.db"
'   db.Exec "CREATE TABLE t(a,b)"
'   Dim rs As CSqliteStmt
'   Set rs = db.Prepare("SELECT a,b FROM t WHERE a>?")
'   rs.BindLong 1, 5
'   Do While rs.StepRow: Debug.Print rs.ColText(0): Loop
'   rs.Finalize
'-------------------------------------------------------------------------

Private m_db As Long

Public Function OpenDb(ByVal path As String, Optional ByVal CreateIfMissing As Boolean = True) As Boolean
    Dim ba() As Byte, flags As Long, rc As Long
    CloseDb
    ba = SqlToUtf8(path)
    flags = SQLITE_OPEN_READWRITE
    If CreateIfMissing Then flags = flags Or SQLITE_OPEN_CREATE
    rc = vbsqlite3_open_v2(VarPtr(ba(0)), VarPtr(m_db), flags, 0)
    If rc <> SQLITE_OK Then
        ' m_db may still be non-zero on failure; grab msg then close
        Dim msg As String
        msg = LastError
        CloseDb
        Err.Raise vbObjectError + rc, "CSqlite.OpenDb", "Could not open '" & path & "': " & msg
    End If
    OpenDb = True
End Function

Public Sub CloseDb()
    If m_db <> 0 Then
        vbsqlite3_close_v2 m_db
        m_db = 0
    End If
End Sub

Public Property Get Handle() As Long
    Handle = m_db
End Property

Public Property Get IsOpen() As Boolean
    IsOpen = (m_db <> 0)
End Property

Public Property Get LastError() As String
    If m_db <> 0 Then LastError = SqlUtf8PtrToStr(vbsqlite3_errmsg(m_db))
End Property

Public Property Get Version() As String
    Version = QueryScalar("SELECT sqlite_version()")
End Property

' Non-row SQL: DDL / INSERT / UPDATE / PRAGMA / BEGIN / COMMIT. Raises on error.
Public Function Exec(ByVal Sql As String) As Boolean
    Dim ba() As Byte, rc As Long
    ba = SqlToUtf8(Sql)
    rc = vbsqlite3_exec(m_db, VarPtr(ba(0)), 0, 0, 0)
    If rc <> SQLITE_OK Then Err.Raise vbObjectError + rc, "CSqlite.Exec", LastError & "  [" & Left$(Sql, 200) & "]"
    Exec = True
End Function

Public Function Prepare(ByVal Sql As String) As CSqliteStmt
    Dim ba() As Byte, hStmt As Long, rc As Long
    ba = SqlToUtf8(Sql)
    rc = vbsqlite3_prepare_v2(m_db, VarPtr(ba(0)), -1, VarPtr(hStmt), 0)
    If rc <> SQLITE_OK Then Err.Raise vbObjectError + rc, "CSqlite.Prepare", LastError & "  [" & Left$(Sql, 200) & "]"
    Set Prepare = New CSqliteStmt
    Prepare.frInit hStmt, m_db
End Function

' Convenience: first column of first row as string ("" if no rows).
Public Function QueryScalar(ByVal Sql As String) As String
    Dim st As CSqliteStmt
    Set st = Prepare(Sql)
    If st.StepRow Then QueryScalar = st.ColText(0)
    st.Finalize
End Function

' Convenience: COUNT(*)-style scalar as Long.
Public Function QueryLong(ByVal Sql As String) As Long
    Dim st As CSqliteStmt
    Set st = Prepare(Sql)
    If st.StepRow Then QueryLong = st.ColLong(0)
    st.Finalize
End Function

Public Sub BeginTrans()
    Exec "BEGIN"
End Sub

Public Sub Commit()
    Exec "COMMIT"
End Sub

Public Sub Rollback()
    Exec "ROLLBACK"
End Sub

' Raw int64 rowid as Currency (bit pattern; value = rowid/10000). See CSqliteStmt.ColI64 note.
Public Property Get LastInsertId() As Currency
    LastInsertId = vbsqlite3_last_insert_rowid(m_db)
End Property

Public Property Get Changes() As Long
    Changes = vbsqlite3_changes(m_db)
End Property

' Speed knobs worth setting once after OpenDb for bulk import:
'   db.Exec "PRAGMA journal_mode=WAL"
'   db.Exec "PRAGMA synchronous=NORMAL"
'   db.Exec "PRAGMA temp_store=MEMORY"
Private Sub Class_Terminate()
    CloseDb
End Sub
