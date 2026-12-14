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

'Remote automation surface for the filterList test host.
'Registered in the ROT by frmHost; all methods use simple types so they
'late bind cleanly across process (and 32/64 bit) boundaries.
'Timing methods return milliseconds (Double, QPC based).

'Friend, not Public: a public member typed as a private object (the form)
'makes the ROT marshal fail with VB error 98 (0x800A0062)
Private m_host As frmHost
Private words() As String

Friend Property Set host(f As frmHost)
    Set m_host = f
End Property

Friend Property Get host() As frmHost
    Set host = m_host
End Property

Private Sub Class_Initialize()
    words = Split("alpha,bravo,charlie,delta,echo,foxtrot,golf,hotel,india,juliet,kilo,lima,mike," & _
                  "november,oscar,papa,quebec,romeo,sierra,tango,uniform,victor,whiskey,xray,yankee,zulu," & _
                  "taco,burrito,red,green,blue,cmd,mnu,lv,txt,form,class,module,error,warning,info", ",")
End Sub

Function Ping() As String
    Ping = "pong pid=" & GetCurrentProcessId()
End Function

'---------------- data ----------------

'clears and loads n generated rows, returns ms
'batched=True wraps in BeginUpdate/EndUpdate (one filter pass), False = AddItem per row (filter per row)
Function Load(ByVal n As Long, Optional ByVal seed As Long = 1, Optional ByVal batched As Boolean = True) As Double
    Dim i As Long, t0 As Double, nw As Long
    Dim d As String, k As Long

    host.fl.Clear True
    host.fl.SetColumnHeaders "name,desc,num,hex,tag", "1600,3200,1000,1200"

    Rnd -1
    Randomize seed
    nw = UBound(words) + 1

    t0 = NowMs()
    If batched Then host.fl.BeginUpdate
    For i = 1 To n
        d = words(Int(Rnd * nw)) & " " & words(Int(Rnd * nw)) & " " & words(Int(Rnd * nw))
        k = Int(Rnd * 100000)
        host.fl.AddItem "item " & Format$(i, "000000"), d, CStr(k), Hex$(k * 7 + i), words(Int(Rnd * nw))
    Next
    If batched Then host.fl.EndUpdate
    Load = NowMs() - t0
End Function

Sub ClearAll()
    host.fl.Clear True
End Sub

'add one row with explicit values (csv: name,desc,num,hex,tag)
Function AddRow(ByVal csv As String) As Long
    Dim a() As String, li As Object, i As Long
    a = Split(csv, ",")
    Set li = host.fl.AddItem(a(0))
    If Not li Is Nothing Then
        For i = 1 To UBound(a)
            li.SubItems(i) = a(i)
        Next
    End If
    AddRow = host.fl.mainLV.ListItems.Count
End Function

Sub SetHeaders(ByVal csv As String, Optional ByVal widths As String = "")
    host.fl.SetColumnHeaders csv, widths
End Sub

'---------------- filter input ----------------

'sets filter text directly (one Change event), waits until idle, returns total ms
Function SetFilter(ByVal s As String, Optional ByVal timeoutMs As Long = 60000) As Double
    Dim t0 As Double
    t0 = NowMs()
    host.fl.Filter = s
    WaitIdle timeoutMs
    SetFilter = NowMs() - t0
End Function

'types s one WM_CHAR at a time into the filter textbox (real keypress path),
'optionally presses Enter, then waits idle. returns total ms
Function TypeText(ByVal s As String, Optional ByVal pressEnter As Boolean = False, Optional ByVal timeoutMs As Long = 60000) As Double
    Dim t0 As Double, i As Long, h As Long
    h = TextHwnd()
    If h = 0 Then TypeText = -1: Exit Function
    t0 = NowMs()
    For i = 1 To Len(s)
        SendMessage h, WM_CHAR, Asc(Mid$(s, i, 1)), 0
    Next
    If pressEnter Then SendMessage h, WM_CHAR, 13, 0
    WaitIdle timeoutMs
    TypeText = NowMs() - t0
End Function

'send a single char code to the filter textbox (8=backspace 13=enter 27=esc)
Function SendChar(ByVal code As Long, Optional ByVal timeoutMs As Long = 60000) As Double
    Dim t0 As Double, h As Long
    h = TextHwnd()
    If h = 0 Then SendChar = -1: Exit Function
    t0 = NowMs()
    SendMessage h, WM_CHAR, code, 0
    WaitIdle timeoutMs
    SendChar = NowMs() - t0
End Function

'send keydown/up of a virtual key to whichever listview is visible (46=delete)
Function ListKey(ByVal vk As Long) As Double
    Dim t0 As Double, h As Long
    h = ListHwnd()
    If h = 0 Then ListKey = -1: Exit Function
    t0 = NowMs()
    SendMessage h, WM_KEYDOWN, vk, 0
    SendMessage h, WM_KEYUP, vk, 0
    WaitIdle 60000
    ListKey = NowMs() - t0
End Function

'pump messages until control reports not busy (filter running or timer pending)
Function WaitIdle(Optional ByVal timeoutMs As Long = 60000) As Double
    Dim t0 As Double
    t0 = NowMs()
    Do
        DoEvents
        If Not host.fl.Busy Then Exit Do
        If NowMs() - t0 > timeoutMs Then WaitIdle = -1: Exit Function
        Sleep 1
    Loop
    WaitIdle = NowMs() - t0
End Function

'---------------- state ----------------

Function LastMessage() As String
    LastMessage = host.fl.LastMessage
End Function

Sub SetIncludeHex(ByVal b As Boolean)
    host.fl.IncludeHex = b
End Sub

Sub SetAutomation(ByVal b As Boolean)
    host.fl.Automation = b
End Sub

'type a /command and press enter, returns LastMessage
Function Command(ByVal s As String) As String
    TypeText s, True
    Command = host.fl.LastMessage
End Function

'feed a fake ADO recordset (n rows, cols name/id) through LoadRecordset, returns its result
Function LoadRs(ByVal n As Long) As Long
    Dim rs As Object, i As Long
    Set rs = CreateObject("ADODB.Recordset")
    rs.Fields.Append "name", 8   'adBSTR
    rs.Fields.Append "id", 3     'adInteger
    rs.Open
    For i = 1 To n
        rs.AddNew Array("name", "id"), Array("row" & i, i)
    Next
    rs.MoveFirst
    LoadRs = host.fl.LoadRecordset(rs)
End Function

Function Elements(Optional ByVal selectedOnly As Boolean = False, Optional ByVal incHeader As Boolean = True, Optional ByVal autoPad As Boolean = True) As String
    Elements = host.fl.GetAllElements(selectedOnly, incHeader, autoPad)
End Function

'GetAllElements() with no args, exactly how sysanalyzer's reports call it
Function ElementsDefault() As String
    ElementsDefault = host.fl.GetAllElements()
End Function

Function HeadersText(Optional ByVal sep As String = vbTab) As String
    HeadersText = host.fl.GetHeadersText(sep)
End Function

'GetLineContents of row n (1 based) of the visible list
Function LineContents(ByVal n As Long, Optional ByVal sep As String = vbTab) As String
    LineContents = host.fl.GetLineContents(host.fl.currentLV.ListItems(n), sep)
End Function

Function LastColWidth() As Long
    With host.fl.mainLV.ColumnHeaders
        LastColWidth = .Item(.Count).Width
    End With
End Function

Function Headers() As String
    Dim i As Long, r As String
    For i = 1 To host.fl.mainLV.ColumnHeaders.Count
        r = r & host.fl.mainLV.ColumnHeaders(i).Text & "|"
    Next
    Headers = r
End Function

#If FL_PROFILE Then
Function Profile() As String
    Profile = host.fl.ProfileReport
End Function
#End If

Function LastFilterMs() As Double
    LastFilterMs = host.fl.LastFilterMs
End Function

Function FilterRuns() As Long
    FilterRuns = host.fl.FilterRuns
End Function

Function Busy() As Boolean
    Busy = host.fl.Busy
End Function

Function FilterText() As String
    FilterText = host.fl.Filter
End Function

Function VisibleCount() As Long
    VisibleCount = host.fl.currentLV.ListItems.Count
End Function

Function MainCount() As Long
    MainCount = host.fl.mainLV.ListItems.Count
End Function

Function FilterShown() As Boolean
    FilterShown = host.fl.isFilterDisplayed
End Function

Function GetFilterColumn() As Long
    GetFilterColumn = host.fl.FilterColumn
End Function

Sub SetFilterColumn(ByVal n As Long)
    host.fl.FilterColumn = n
End Sub

Sub SetAllowDelete(ByVal b As Boolean)
    host.fl.AllowDelete = b
End Sub

Sub SetMultiSelect(ByVal b As Boolean)
    host.fl.MultiSelect = b
End Sub

'select rows by 1 based index in the visible list (csv of indexes, or "all")
Function SelectRows(ByVal csv As String) As Long
    Dim v, lvw As Object
    Set lvw = host.fl.currentLV
    Dim li As Object
    For Each li In lvw.ListItems 'listview auto selects row 1, start clean
        li.Selected = False
    Next
    If LCase$(csv) = "all" Then
        host.fl.SelectAll True
    Else
        For Each v In Split(csv, ",")
            lvw.ListItems(CLng(v)).Selected = True
        Next
    End If
    SelectRows = host.fl.SelCount
End Function

'sort the visible list by column (1 based), returns ms
Function Sort(ByVal col As Long) As Double
    Dim t0 As Double
    t0 = NowMs()
    host.fl.triggerColumnSort col
    Sort = NowMs() - t0
End Function

'one line summary
Function Info() As String
    Info = "main=" & MainCount() & " visible=" & VisibleCount() & " filterShown=" & FilterShown() & _
           " filter='" & FilterText() & "' col=" & GetFilterColumn() & " runs=" & FilterRuns() & _
           " lastMs=" & Format$(LastFilterMs(), "0.00") & " busy=" & Busy()
End Function

'tab separated dump of visible list (header + up to maxRows rows)
Function Dump(Optional ByVal maxRows As Long = 20) As String
    Dim a() As String, n As Long, i As Long, r As String
    a = Split(host.fl.GetAllElements(), vbCrLf)
    n = UBound(a)
    If n > maxRows + 1 Then n = maxRows + 1
    For i = 0 To n
        r = r & a(i) & vbCrLf
    Next
    If UBound(a) > n Then r = r & "... (" & (UBound(a) - 1) & " rows)" & vbCrLf
    Dump = r
End Function

'column text of visible list (1 based column)
Function Column(ByVal col As Long) As String
    Column = host.fl.GetAllText(col - 1)
End Function

'---------------- misc ----------------

Function FormHwnd() As Long
    FormHwnd = host.hwnd
End Function

Function TextHwnd() As Long
    TextHwnd = FindDescendant(host.hwnd, "TextBox")
End Function

Function ListHwnd() As Long
    ListHwnd = FindDescendant(host.hwnd, "ListView", True)
End Function

Sub Quit()
    host.tmrQuit.Enabled = True
End Sub
