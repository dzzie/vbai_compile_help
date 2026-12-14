VB6 SQLite data-layer helpers (reference patterns)
==================================================
  modSqlUtil.bas   UTF-8 <-> UTF-16 helpers (SqlToUtf8, Utf8BytesToStr, SqlUtf8PtrToStr).
  CSqlite.cls      Connection: OpenDb/CloseDb/Exec/Prepare/QueryScalar/QueryLong/
                   BeginTrans/Commit/Rollback/LastInsertId/Changes/Version.
  CSqliteStmt.cls  Prepared statement / forward-only recordset: StepRow, ColText/ColLong/
                   ColI64/ColType/IsNull, BindText/BindLong/BindI64/BindNull, Reset/Finalize.

External deps (not included):
  wqweto/vbsqlite: debug_sqlite3.dll (32-bit stdcall) + mdSqlite.bas + mdSqliteHelper.bas.
  Plain Declare bindings; DLL sits next to the EXE, LoadLibrary it in Form_Load for IDE runs,
  no COM registration.

All source is CRLF + ANSI(1252), no BOM.
