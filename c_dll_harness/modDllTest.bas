Attribute VB_Name = "modDllTest"
Option Explicit

' VB6 <-> C data passing harness. Each line of output is a measured fact.
'   dlltest.exe          run the main checks
'   dlltest.exe leaks    run the leak checks (slower)
'   dlltest.exe cdecl    call a __cdecl export through a Declare
'   dlltest.exe crash    access violation inside the DLL

' ---------------------------------------------------------------- console output
Private Declare Function GetStdHandle Lib "kernel32" (ByVal nStdHandle As Long) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As Long, lpBuffer As Any, _
    ByVal nBytes As Long, lpWritten As Long, ByVal lpOverlapped As Long) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Dest As Any, Src As Any, ByVal n As Long)

' ---------------------------------------------------------------- memory counter for leak tests
Private Type PROCESS_MEMORY_COUNTERS
    cb As Long
    PageFaultCount As Long
    PeakWorkingSetSize As Long
    WorkingSetSize As Long
    QuotaPeakPagedPoolUsage As Long
    QuotaPagedPoolUsage As Long
    QuotaPeakNonPagedPoolUsage As Long
    QuotaNonPagedPoolUsage As Long
    PagefileUsage As Long
    PeakPagefileUsage As Long
End Type
Private Declare Function GetCurrentProcess Lib "kernel32" () As Long
Private Declare Function GetProcessMemoryInfo Lib "psapi" (ByVal hProcess As Long, _
    pmc As PROCESS_MEMORY_COUNTERS, ByVal cb As Long) As Long

' ---------------------------------------------------------------- the DLL under test
Private Declare Function AddTwo Lib "cdlltest.dll" (ByVal a As Long, ByVal b As Long) As Long
Private Declare Function AddTwoCdecl Lib "cdlltest.dll" (ByVal a As Long, ByVal b As Long) As Long
Private Declare Function IsPositiveAsBoolean Lib "cdlltest.dll" Alias "IsPositive" (ByVal x As Long) As Boolean
Private Declare Function IsPositiveAsLong Lib "cdlltest.dll" Alias "IsPositive" (ByVal x As Long) As Long
Private Declare Function IsPositiveVB Lib "cdlltest.dll" (ByVal x As Long) As Boolean
Private Declare Function CBoolAsBoolean Lib "cdlltest.dll" Alias "CBoolFalseDirtyEax" () As Boolean
Private Declare Function CBoolAsByte Lib "cdlltest.dll" Alias "CBoolFalseDirtyEax" () As Byte
Private Declare Function CBoolAsLong Lib "cdlltest.dll" Alias "CBoolFalseDirtyEax" () As Long
Private Declare Function To64 Lib "cdlltest.dll" (ByVal hi As Long, ByVal lo As Long) As Currency
Private Declare Function FailWith Lib "cdlltest.dll" (ByVal code As Long) As Long

Private Declare Function AnsiInfo Lib "cdlltest.dll" (ByVal s As String, byteLen As Long) As Long
Private Declare Function FirstByte Lib "cdlltest.dll" (ByVal s As String) As Long
Private Declare Sub FillString Lib "cdlltest.dll" (ByVal s As String, ByVal cSize As Long)
Private Declare Sub SetString Lib "cdlltest.dll" (s As String)
Private Declare Function RetAnsi Lib "cdlltest.dll" () As String
Private Declare Function RetWide Lib "cdlltest.dll" () As String

Private Declare Function WideLen Lib "cdlltest.dll" (ByVal p As Long) As Long
Private Declare Function WideFirst Lib "cdlltest.dll" (ByVal p As Long) As Long
Private Declare Sub AppendW Lib "cdlltest.dll" (ByVal pbs As Long)
Private Declare Function RetWideOwned Lib "cdlltest.dll" () As Long

Private Declare Sub GetTextV Lib "cdlltest.dll" (v As Variant)
Private Declare Function RetVar Lib "cdlltest.dll" () As Variant
Private Declare Function VariantType Lib "cdlltest.dll" (v As Variant) As Long

Private Declare Function SumPtr Lib "cdlltest.dll" (first As Long, ByVal n As Long) As Long
Private Declare Function SumSA Lib "cdlltest.dll" (arr() As Long, sum As Long) As Long
Private Declare Function GetBytes Lib "cdlltest.dll" () As Byte()
Private Declare Function ArrayFeatures Lib "cdlltest.dll" (b() As Byte) As Long
Private Declare Function FillBytes Lib "cdlltest.dll" (b() As Byte) As Long
Private Declare Sub GetNames Lib "cdlltest.dll" (v As Variant)

Private Declare Function CallMe Lib "cdlltest.dll" (ByVal fn As Long, ByVal a As Long, ByVal b As Long) As Long

Private Type T1
    b As Byte
    l As Long
    i As Integer
    d As Double
    s As String * 5
    tail As Long
End Type
Private Declare Function StructPack4 Lib "cdlltest.dll" (t As T1, offs As Long) As Long
Private Declare Function StructPack8 Lib "cdlltest.dll" (t As T1) As Long

Private Declare Sub LeakOne Lib "cdlltest.dll" ()
Private Declare Function Crash Lib "cdlltest.dll" () As Long

Private Declare Function NoSuchExport Lib "cdlltest.dll" () As Long
Private Declare Function InMissingDll Lib "no_such_library.dll" () As Long

Private Const OMEGA As Long = &H3A9

' ================================================================ helpers

Private Sub outln(ByVal s As String)
    Dim b() As Byte, w As Long
    s = s & vbCrLf
    b = StrConv(s, vbFromUnicode)
    WriteFile GetStdHandle(-11&), b(0), UBound(b) + 1, w, 0&
End Sub

Private Function Shown(ByVal s As String) As String
    ' make embedded nulls and non-ANSI characters visible
    Dim i As Long, c As Long, r As String
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1)) And &HFFFF&
        If c = 0 Then
            r = r & "{0}"
        ElseIf c > 255 Then
            r = r & "{U+" & Hex$(c) & "}"
        Else
            r = r & Mid$(s, i, 1)
        End If
    Next
    Shown = r
End Function

Private Function PrivateKB() As Long
    Dim pmc As PROCESS_MEMORY_COUNTERS
    pmc.cb = LenB(pmc)
    GetProcessMemoryInfo GetCurrentProcess(), pmc, pmc.cb
    PrivateKB = pmc.PagefileUsage \ 1024
End Function

Public Function CbAdd(ByVal a As Long, ByVal b As Long) As Long
    CbAdd = a + b
End Function

Private Function AryIsEmpty(b() As Byte) As Boolean
    On Error GoTo EH
    Dim u As Long
    u = UBound(b)
    Exit Function
EH:
    AryIsEmpty = True
End Function

' ================================================================ main

Public Sub Main()
    Select Case LCase$(Trim$(Command$))
        Case "leaks": RunLeaks
        Case "cdecl": RunCdecl
        Case "crash": RunCrash
        Case Else: RunMain
    End Select
End Sub

Private Sub RunMain()
    Dim r As Long, s As String, v As Variant, c As Currency, bl As Boolean
    Dim b() As Byte, fixedB(3) As Byte, a(4) As Long, i As Long, total As Long
    Dim names() As String, t As T1, offs(4) As Long, p As Long

    On Error Resume Next

    outln "== numbers"
    outln "AddTwo(2,3) = " & AddTwo(2, 3)

    bl = IsPositiveAsBoolean(5)
    outln "BOOL declared As Boolean: CInt(x)=" & CInt(bl) & "  CInt(Not x)=" & CInt(Not bl) & _
          "  [If Not x] branch taken: " & IIf(Not bl, "YES (wrong)", "no")
    outln "BOOL declared As Long:    x=" & IsPositiveAsLong(5) & "  (x <> 0)=" & (IsPositiveAsLong(5) <> 0)
    bl = IsPositiveVB(5)
    outln "VARIANT_BOOL As Boolean:  CInt(x)=" & CInt(bl) & "  CInt(Not x)=" & CInt(Not bl)

    bl = CBoolAsBoolean()
    outln "C bool false (AL=0, junk above) As Boolean: CInt=" & CInt(bl) & "  If x branch taken: " & IIf(bl, "YES (wrong)", "no")
    outln "C bool false (AL=0, junk above) As Byte: " & CBoolAsByte() & "   As Long: &H" & Hex$(CBoolAsLong())
    c = To64(0, 12345)
    outln "To64(0,12345) as Currency = " & c & "   (raw 64 bit int / 10000)"
    c = To64(&H11223344, &H55667788)
    CopyMemory a(0), c, 8
    outln "To64(&H11223344,&H55667788) raw = " & Hex$(a(1)) & Hex$(a(0))

    FailWith 1234
    outln "SetLastError(1234) -> Err.LastDllError = " & Err.LastDllError

    outln "== strings through a Declare (ANSI conversion)"
    s = "abc"
    r = AnsiInfo(s, p)
    outln "ByVal ""abc"": strlen=" & r & "  SysStringByteLen((BSTR)psz)=" & p & "  (LenB in VB=" & LenB(s) & ")"
    outln "ByVal ChrW(&H3A9): first byte C sees = " & FirstByte(ChrW$(OMEGA)) & "  (63 = '?', unicode lost)"
    r = AnsiInfo(vbNullString, p)
    outln "ByVal vbNullString: strlen=" & r & " (-1 means C got NULL)"
    r = AnsiInfo("", p)
    outln "ByVal """": strlen=" & r & " (0 means C got a valid empty string)"

    s = Space$(32)
    FillString s, Len(s)
    outln "FillString: [" & Left$(s, InStr(s, vbNullChar) - 1) & "]"

    s = "short"
    SetString s
    outln "SetString ByRef (SysAllocStringByteLen): [" & s & "] Len=" & Len(s)

    s = RetAnsi()
    outln "As String return, C used SysAllocStringByteLen: [" & Shown(s) & "] Len=" & Len(s)
    s = RetWide()
    outln "As String return, C used SysAllocString(L..):   [" & Shown(s) & "] Len=" & Len(s)

    outln "== strings with no conversion"
    s = "w" & ChrW$(OMEGA) & "de"
    outln "StrPtr: WideLen=" & WideLen(StrPtr(s)) & "  WideFirst(ChrW(&H3A9))=" & Hex$(WideFirst(StrPtr(ChrW$(OMEGA))))
    Dim sNull As String
    outln "StrPtr of an unset String = " & StrPtr(sNull) & "  (C gets NULL)"
    s = "vb" & ChrW$(OMEGA)
    AppendW VarPtr(s)
    outln "VarPtr(s) -> BSTR*, C appends: [" & Shown(s) & "]"

    s = vbNullString
    p = RetWideOwned()
    CopyMemory ByVal VarPtr(s), p, 4
    outln "As Long + CopyMemory into VarPtr(s): [" & Shown(s) & "]"

    outln "== variants"
    v = 12345
    GetTextV v
    outln "GetTextV (VariantClear + VT_BSTR): [" & Shown(CStr(v)) & "] TypeName=" & TypeName(v)
    v = RetVar()
    outln "VARIANT returned by value, As Variant: [" & Shown(CStr(v)) & "] TypeName=" & TypeName(v)
    Dim va() As Variant
    ReDim va(1)
    outln "vt seen by C: Variant holding Long=" & Hex$(VariantType(CVar(5&))) & _
          "  Array(1,2)=" & Hex$(VariantType(Array(1, 2)))
    v = va
    outln "vt seen by C: Variant holding a Variant() copy=" & Hex$(VariantType(v))
    outln "vt seen by C: Variant() array variable passed directly=" & Hex$(VariantType(va))
    Dim lv As Long: lv = 7
    outln "vt seen by C: Long variable passed directly=" & Hex$(VariantType(lv))

    outln "== arrays"
    For i = 0 To 4: a(i) = i + 1: Next
    outln "SumPtr(a(0), UBound+1) = " & SumPtr(a(0), UBound(a) + 1) & "   SumPtr(a(0), UBound) = " & SumPtr(a(0), UBound(a)) & " (off by one)"
    r = SumSA(a, total)
    outln "SumSA(a()) rc=" & r & " sum=" & total
    Dim dynL() As Long
    r = SumSA(dynL, total)
    outln "SumSA(never ReDim'd array) rc=" & r & " (1 = C got NULL)"

    b = GetBytes()
    outln "GetBytes() As Byte(): UBound=" & UBound(b) & " last=" & Hex$(b(UBound(b))) & " first=" & Hex$(b(0))

    Erase b
    outln "ArrayFeatures(empty dynamic)=" & ArrayFeatures(b) & "  (-1 = NULL)"
    ReDim b(9)
    outln "ArrayFeatures(ReDim b(9))=&H" & Hex$(ArrayFeatures(b)) & "   ArrayFeatures(Dim fixedB(3))=&H" & Hex$(ArrayFeatures(fixedB))
    r = FillBytes(b)
    outln "FillBytes(dynamic with data) rc=" & r & " -> [" & StrConv(b, vbUnicode) & "] UBound=" & UBound(b)
    r = FillBytes(fixedB)
    outln "FillBytes(fixed array) rc=" & r & " (0 = refused, fixed size)"

    GetNames v
    names = v
    outln "GetNames VT_ARRAY|VT_BSTR -> String(): " & names(0) & "," & names(1) & "," & Shown(names(2)) & "  vt=&H" & Hex$(VarType(v))

    outln "== callbacks"
    outln "CallMe(AddressOf CbAdd, 20, 22) = " & CallMe(AddressOf CbAdd, 20, 22)

    outln "== UDTs"
    t.d = 1.25: t.s = "abcde": t.tail = 0
    r = StructPack4(t, offs(0))
    outln "pack(4): C sizeof=" & r & " offsets l=" & offs(0) & " i=" & offs(1) & " d=" & offs(2) & " s=" & offs(3) & " tail=" & offs(4)
    outln "pack(4): d=" & t.d & " (want 2.5)  s=" & t.s & " (want Zbcde)  tail=&H" & Hex$(t.tail) & " (want 11223344)"
    outln "VB Len(t)=" & Len(t) & "  LenB(t)=" & LenB(t)
    t.d = 1.25: t.tail = 0
    r = StructPack8(t)
    outln "default packing: C sizeof=" & r & "  d=" & t.d & " (want 2.5)  tail=&H" & Hex$(t.tail) & " (want 11223344)"

    outln "== errors"
    Err.Clear: r = NoSuchExport()
    outln "missing export: Err " & Err.Number & " " & Err.Description
    Err.Clear: r = InMissingDll()
    outln "missing dll: Err " & Err.Number & " " & Err.Description

    outln "DONE"
End Sub

Private Sub LeakLine(ByVal label As String, ByVal before As Long)
    outln Left$(label & Space$(52), 52) & " +" & (PrivateKB() - before) & " KB"
End Sub

Private Sub RunLeaks()
    Const N As Long = 200000
    Dim i As Long, k As Long, s As String, v As Variant, b() As Byte, p As Long

    outln "== leak checks, " & N & " calls each, growth in private bytes"
    ' warm up the OLE string cache and the runtime
    For i = 1 To 1000: s = RetAnsi(): GetTextV v: b = GetBytes(): Next

    k = PrivateKB(): For i = 1 To N: LeakOne: Next
    LeakLine "LeakOne (control: leaks 1 BSTR per call)", k
    k = PrivateKB(): For i = 1 To N: s = "x": SetString s: Next
    LeakLine "SetString ByRef (free + SysAllocStringByteLen)", k
    k = PrivateKB(): For i = 1 To N: s = RetAnsi(): Next
    LeakLine "As String return of an ANSI BSTR", k
    k = PrivateKB(): For i = 1 To N: s = RetWide(): Next
    LeakLine "As String return of a unicode BSTR", k
    k = PrivateKB(): For i = 1 To N: s = "abc": AppendW VarPtr(s): Next
    LeakLine "VarPtr(s) BSTR* realloc", k
    k = PrivateKB(): For i = 1 To N: s = vbNullString: p = RetWideOwned(): CopyMemory ByVal VarPtr(s), p, 4: Next
    LeakLine "As Long + CopyMemory ownership", k
    k = PrivateKB(): For i = 1 To N: GetTextV v: Next
    LeakLine "Variant out (VariantClear first)", k
    k = PrivateKB(): For i = 1 To N: v = RetVar(): Next
    LeakLine "Variant returned by value", k
    k = PrivateKB(): For i = 1 To N: b = GetBytes(): Next
    LeakLine "Byte() returned as SAFEARRAY*", k
    k = PrivateKB(): For i = 1 To N: ReDim b(9): FillBytes b: Next
    LeakLine "FillBytes into a dynamic array with data", k
    k = PrivateKB(): For i = 1 To N: GetNames v: Next
    LeakLine "Variant VT_ARRAY|VT_BSTR out", k
    outln "DONE"
End Sub

Private Sub RunCdecl()
    ' Compiled VB pushes the args and never pops them after the call (stdcall callee is supposed to).
    ' Each cdecl call leaves 8 bytes on the stack until this procedure returns ("mov esp,ebp").
    ' The exe has a 1 MB stack, so about 130,000 calls in one procedure is the limit.
    CdeclLoop 100000
    CdeclLoop 200000
End Sub

Private Sub CdeclLoop(ByVal n As Long)
    Dim i As Long, r As Long
    On Error GoTo EH
    For i = 1 To n
        r = AddTwoCdecl(i, 1)
    Next
    outln "cdecl export called " & n & " times in one procedure: last result=" & r & " (no error raised)"
    Exit Sub
EH:
    outln "cdecl export, " & n & " calls in one procedure: Err " & Err.Number & " " & Err.Description & " after " & (i - 1) & " calls"
End Sub

Private Sub RunCrash()
    On Error GoTo EH
    outln "calling Crash() with On Error GoTo active..."
    Crash
    outln "returned (unexpected)"
    Exit Sub
EH:
    outln "trapped as VB error " & Err.Number & " " & Err.Description
End Sub
