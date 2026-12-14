VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CSqliteStmt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'-------------------------------------------------------------------------
' Prepared statement / forward-only recordset over mdSqlite.bas.
' Column indexes are 0-based (SQLite); bind parameter indexes are 1-based.
'-------------------------------------------------------------------------

Private m_stmt As Long
Private m_db   As Long

Friend Sub frInit(ByVal hStmt As Long, ByVal hDb As Long)
    m_stmt = hStmt
    m_db = hDb
End Sub

Public Property Get Handle() As Long
    Handle = m_stmt
End Property

' Advance to the next row. True = a row is available, False = no more rows.
Public Function StepRow() As Boolean
    Dim rc As Long
    rc = vbsqlite3_step(m_stmt)
    Select Case rc
        Case SQLITE_ROW:  StepRow = True
        Case SQLITE_DONE: StepRow = False
        Case Else:        Err.Raise vbObjectError + rc, "CSqliteStmt.StepRow", SqlUtf8PtrToStr(vbsqlite3_errmsg(m_db))
    End Select
End Function

' Re-run the same prepared statement (call before re-binding for the next iteration).
Public Sub Reset()
    vbsqlite3_reset m_stmt
End Sub

Public Sub Finalize()
    If m_stmt <> 0 Then
        vbsqlite3_finalize m_stmt
        m_stmt = 0
    End If
End Sub

'--- column readers (0-based) --------------------------------------------

Public Property Get ColCount() As Long
    ColCount = vbsqlite3_column_count(m_stmt)
End Property

Public Function ColType(ByVal i As Long) As Long          ' SQLITE_INTEGER/FLOAT/TEXT/BLOB/NULL
    ColType = vbsqlite3_column_type(m_stmt, i)
End Function

Public Function IsNull(ByVal i As Long) As Boolean
    IsNull = (vbsqlite3_column_type(m_stmt, i) = SQLITE_NULL)
End Function

Public Function ColText(ByVal i As Long) As String
    ColText = SqlUtf8PtrToStr(vbsqlite3_column_text(m_stmt, i))
End Function

Public Function ColLong(ByVal i As Long) As Long
    ColLong = vbsqlite3_column_int(m_stmt, i)
End Function

' NOTE: SQLite int64 arrives as a Currency holding the raw 64-bit pattern,
' so the Currency *value* == realInt64 / 10000. Fine for round-tripping a
' value straight back into BindI64. To display a true integer that overflows
' a Long (e.g. nanosecond ts), read it with ColText instead - SQLite renders
' the full decimal string regardless of storage class.
Public Function ColI64(ByVal i As Long) As Currency
    ColI64 = vbsqlite3_column_int64(m_stmt, i)
End Function

'--- bind parameters (1-based) -------------------------------------------
' TEXT/BLOB are bound with SQLITE_TRANSIENT so SQLite copies immediately and
' we never have to keep the VB buffer alive past the call.

Public Sub BindText(ByVal idx As Long, ByVal s As String)
    Dim ba() As Byte
    ba = SqlToUtf8(s)                       ' UBound == byte length (excl. terminator)
    vbsqlite3_bind_text m_stmt, idx, VarPtr(ba(0)), UBound(ba), SQLITE_TRANSIENT
End Sub

Public Sub BindLong(ByVal idx As Long, ByVal v As Long)
    vbsqlite3_bind_int m_stmt, idx, v
End Sub

Public Sub BindI64(ByVal idx As Long, ByVal v As Currency)
    vbsqlite3_bind_int64 m_stmt, idx, v
End Sub

Public Sub BindNull(ByVal idx As Long)
    vbsqlite3_bind_null m_stmt, idx
End Sub

Private Sub Class_Terminate()
    Finalize
End Sub
