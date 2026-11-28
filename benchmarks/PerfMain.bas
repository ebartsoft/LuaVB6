Attribute VB_Name = "PerfMain"
'===============================================================================
' Lua performance benchmark - main driver
'
' Compares a Lua4VB6 reference DLL with the Lua548VB6 32-bit and 64-bit
' profile DLLs. Each engine is loaded at runtime; the same scripts and the same
' C-API calls are used for every engine.
'
' Usage:
'   LuaPerf.exe [reference.dll] [vb32.dll] [vb64.dll]
'
' Default paths are resolved relative to the benchmark folder. See README.md.
'===============================================================================
Option Explicit

Public Type PerfEngine
    Available As Boolean
    Supports64 As Boolean
    State As Long
    hLib As Long
    pNewState As Long
    pOpenLibs As Long
    pLoadString As Long
    pPCallK As Long
    pToLString As Long
    pClose As Long
    pSetTop As Long
End Type

Private Const RUNS As Long = 3
Private Const CASE_COUNT As Long = 10

Private Type PerfCase
    Name As String
    code As String
    Reps As Long
    Needs64 As Boolean
End Type

Private Type QPC
    lo As Long
    hi As Long
End Type

Private Declare Function QueryPerformanceCounter Lib "kernel32" (ByRef c As QPC) As Long
Private Declare Function QueryPerformanceFrequency Lib "kernel32" (ByRef f As QPC) As Long

Private Declare Function LoadLibraryEx Lib "kernel32" Alias "LoadLibraryExA" (ByVal lpLibFileName As String, ByVal hFile As Long, ByVal dwFlags As Long) As Long
Private Const LOAD_WITH_ALTERED_SEARCH_PATH As Long = 8
Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long
Private Declare Function FreeLibrary Lib "kernel32" (ByVal hLibModule As Long) As Long

Private mFreq As Double
Private mLog As Long
Private mCaseLimit As Long
Private mEngines(0 To 2) As PerfEngine
Private mCases(0 To CASE_COUNT - 1) As PerfCase
Private mEngineLabel(0 To 2) As String
Private mEnginePath(0 To 2) As String

'--- entry point ---------------------------------------------------------------

Public Sub Main()
    Dim args() As String
    Dim cPath As String
    Dim v32Path As String
    Dim v64Path As String
    Dim results(0 To 2, 0 To CASE_COUNT - 1) As Double
    Dim valid(0 To 2, 0 To CASE_COUNT - 1) As Boolean
    Dim i As Long
    Dim k As Long
    Dim ms As Double
    Dim errMsg As String

    mFreq = QpcFreq()
    OpenLog

    Say "Lua performance comparison"
    Say "Started: " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
    Say "Method: one warm-up pass plus " & CStr(RUNS) & " measured runs per case; best time shown."
    Say "Each run uses a fresh Lua state; state creation and teardown are outside the timer."
    Say "Times are wall-clock milliseconds for the whole case, repetitions included."
    Say ""

    args = SplitCommand(Command$)
    cPath = PickPath(ArgAt(args, 0), _
        App.path & "\lua4vb6\LUA.DLL", _
        App.path & "\..\lua4vb6\LUA.DLL", _
        App.path & "\..\..\lua4vb6\LUA.DLL")
    v32Path = PickPath(ArgAt(args, 1), _
        App.path & "\LUA_VB32.DLL", _
        App.path & "\..\32bit\LUA.DLL", _
        App.path & "\..\..\32bit\LUA.DLL")
    v64Path = PickPath(ArgAt(args, 2), _
        App.path & "\LUA_VB64.DLL", _
        App.path & "\..\64bit\LUA.DLL", _
        App.path & "\..\..\64bit\LUA.DLL")

    Say "Reference DLL: " & ShowPath(cPath)
    Say "VB6 32-bit DLL: " & ShowPath(v32Path)
    Say "VB6 64-bit DLL: " & ShowPath(v64Path)
    Say ""

    If InStr(1, Command$, "--no-ref", vbTextCompare) = 0 Then LoadOne 0, "Lua4VB6", cPath
    If InStr(1, Command$, "--no32", vbTextCompare) = 0 Then LoadOne 1, "VB6-32", v32Path
    If InStr(1, Command$, "--no64", vbTextCompare) = 0 Then LoadOne 2, "VB6-64", v64Path

    InitCases
    mCaseLimit = CASE_COUNT
    If InStr(1, Command$, "--quick", vbTextCompare) > 0 Then mCaseLimit = 2

    For i = 0 To 2
        If mEngines(i).Available Then
            Say "Running " & mEngineLabel(i) & " ..."
            For k = 0 To mCaseLimit - 1
                If mCases(k).Needs64 And Not mEngines(i).Supports64 Then
                    Say "  " & PadR(mCases(k).Name, 18) & " n/a (no 64-bit integers)"
                Else
                    If MeasureCase(mEngines(i), mCases(k), ms, errMsg) Then
                        results(i, k) = ms
                        valid(i, k) = True
                        Say "  " & PadR(mCases(k).Name, 18) & Format$(ms, "0.000") & " ms"
                    Else
                        Say "  " & PadR(mCases(k).Name, 18) & " ERROR: " & errMsg
                    End If
                End If
            Next k
            Say ""
        End If
    Next i

    PrintTable results, valid
    PrintTotals results, valid

    Say ""
    Say "Done: " & Format$(Now, "yyyy-mm-dd hh:nn:ss")

    CloseLog
End Sub

'--- engine setup --------------------------------------------------------------

Private Sub LoadOne(ByVal idx As Long, ByVal label As String, ByVal path As String)
    mEngineLabel(idx) = label
    mEnginePath(idx) = path
    If Len(path) = 0 Or Not FileExists(path) Then
        Say label & ": not found"
        Exit Sub
    End If
    If PerfLoadEngine(mEngines(idx), path) Then
        If Not CreateState(mEngines(idx)) Then
            Say label & ": luaL_newstate failed"
            PerfUnloadEngine mEngines(idx)
            Exit Sub
        End If
        mEngines(idx).Supports64 = PerfProbe64OnState(mEngines(idx), mEngines(idx).State)
        If mEngines(idx).Supports64 Then
            Say label & ": loaded (64-bit integers)"
        Else
            Say label & ": loaded (32-bit integers)"
        End If
    Else
        Say label & ": LoadLibrary/GetProcAddress failed"
    End If
End Sub

'--- benchmark cases -----------------------------------------------------------

Private Sub InitCases()
    mCases(0).Name = "int loop": mCases(0).Reps = 1
    mCases(0).code = "local s=0 for i=1,1000000 do s=s+i end"
    mCases(1).Name = "float loop": mCases(1).Reps = 1
    mCases(1).code = "local s=0.0 for i=1,500000 do s=s+i*0.5 end"
    mCases(2).Name = "array": mCases(2).Reps = 1
    mCases(2).code = "local t={} for i=1,300000 do t[i]=i end local s=0 for i=1,300000 do s=s+t[i] end"
    mCases(3).Name = "hash": mCases(3).Reps = 1
    mCases(3).code = "local t={} for i=1,100000 do t['k'..i]=i end local s=0 for i=1,100000 do s=s+t['k'..i] end"
    mCases(4).Name = "functions": mCases(4).Reps = 1
    mCases(4).code = "local function f(x) return x+1 end local s=0 for i=1,1000000 do s=f(s) end"
    mCases(5).Name = "metatable": mCases(5).Reps = 1
    mCases(5).code = "local C={} C.__index=C function C.new(x) return setmetatable({x=x},C) end function C:add(y) self.x=self.x+y return self.x end local o=C.new(0) for i=1,300000 do o:add(i) end"
    mCases(6).Name = "strings": mCases(6).Reps = 1
    mCases(6).code = "local s='' for i=1,5000 do s=s..'x' end"
    mCases(7).Name = "format": mCases(7).Reps = 1
    mCases(7).code = "local s=0 for i=1,100000 do s=s+#string.format('%d:%s',i,'x') end"
    mCases(8).Name = "sort": mCases(8).Reps = 1
    mCases(8).code = "local t={} for i=1,50000 do t[i]=(i*7919)%100000 end table.sort(t)"
    mCases(9).Name = "int64 math": mCases(9).Reps = 1: mCases(9).Needs64 = True
    mCases(9).code = "local x=0 local m=0x7FFFFFFFFFFFFFFF for i=1,500000 do x=(x+i*0x100000000)&m end"
End Sub

'--- measurement ---------------------------------------------------------------

Private Function MeasureCase(ByRef e As PerfEngine, ByRef c As PerfCase, _
                             ByRef ms As Double, ByRef errMsg As String) As Boolean
    Dim r As Long
    Dim L As Long
    Dim t0 As Double
    Dim t1 As Double
    Dim best As Double
    Dim cur As Double

    ' Warm-up pass, in a fresh state. States are intentionally not closed:
    ' the VB6 DLLs do not support a close/reopen cycle reliably, and the
    ' process exit reclaims them.
    L = NewStateFor(e, errMsg)
    If L = 0 Then Exit Function
    If Not RunCase(e, c, L, errMsg) Then Exit Function

    best = 1E+30
    For r = 1 To RUNS
        L = NewStateFor(e, errMsg)
        If L = 0 Then Exit Function
        t0 = NowSec()
        If Not RunCase(e, c, L, errMsg) Then Exit Function
        t1 = NowSec()
        cur = (t1 - t0) * 1000#
        If cur < best Then best = cur
    Next r

    ms = best
    MeasureCase = True
End Function

Private Function NewStateFor(ByRef e As PerfEngine, ByRef errMsg As String) As Long
    Dim L As Long
    L = PerfNewState(e)
    If L = 0 Then
        errMsg = "luaL_newstate failed"
        Exit Function
    End If
    PerfOpenLibs e, L
    NewStateFor = L
End Function

Private Function RunCase(ByRef e As PerfEngine, ByRef c As PerfCase, _
                         ByVal L As Long, ByRef errMsg As String) As Boolean
    Dim i As Long
    Dim st As Long

    If L = 0 Then
        errMsg = "no Lua state"
        Exit Function
    End If

    For i = 1 To c.Reps
        st = PerfLoadString(e, L, c.code)
        If st <> 0 Then
            errMsg = PerfLastError(e, L)
            Exit Function
        End If
        st = PerfPCall(e, L, 0, 0)
        If st <> 0 Then
            errMsg = PerfLastError(e, L)
            Exit Function
        End If
    Next i

    RunCase = True
End Function

'--- timing --------------------------------------------------------------------

' QPC's low half is an unsigned 32-bit value stored in a signed Long.
' Reading it with CDbl alone turns every counter tick with bit 31 set into
' a ~2^32-tick step backwards, which shows up as rare negative case times.
Private Function QpcValue(ByRef c As QPC) As Double
    Dim lo As Double
    lo = CDbl(c.lo And &H7FFFFFFF)
    If c.lo < 0 Then lo = lo + 2147483648#
    QpcValue = CDbl(c.hi) * 4294967296# + lo
End Function

Private Function QpcFreq() As Double
    Dim f As QPC
    If QueryPerformanceFrequency(f) = 0 Then
        QpcFreq = 1#
    Else
        QpcFreq = QpcValue(f)
    End If
End Function

Private Function NowSec() As Double
    Dim c As QPC
    QueryPerformanceCounter c
    NowSec = QpcValue(c) / mFreq
End Function

'--- report --------------------------------------------------------------------

Private Sub PrintTable(ByRef r() As Double, ByRef v() As Boolean)
    Dim k As Long
    Dim line As String

    Say ""
    Say "Results (best of " & CStr(RUNS) & " runs, milliseconds; lower is better)"
    line = PadR("case", 20) & PadL("Lua4VB6", 12) & PadL("VB6-32", 12) & _
           PadL("VB6-64", 12) & PadL("32/ref", 10) & PadL("64/ref", 10)
    Say line

    For k = 0 To mCaseLimit - 1
        line = PadR(mCases(k).Name, 20)
        line = line & PadL(CellText(r, v, 0, k), 12)
        line = line & PadL(CellText(r, v, 1, k), 12)
        line = line & PadL(CellText(r, v, 2, k), 12)
        line = line & PadL(RatioText(r, v, 1, 0, k), 10)
        line = line & PadL(RatioText(r, v, 2, 0, k), 10)
        Say line
    Next k
End Sub

Private Sub PrintTotals(ByRef r() As Double, ByRef v() As Boolean)
    Dim i As Long
    Dim k As Long
    Dim total(0 To 2) As Double

    For i = 0 To 2
        For k = 0 To mCaseLimit - 1
            If v(i, k) Then total(i) = total(i) + r(i, k)
        Next k
    Next i

    Say ""
    Say "Totals (sum of valid cases)"
    For i = 0 To 2
        If mEngines(i).Available Then
            Say "  " & PadR(mEngineLabel(i), 12) & Format$(total(i), "0.000") & " ms"
        End If
    Next i
    If total(0) > 0# Then
        If mEngines(1).Available And total(1) > 0# Then
            Say "  VB6-32 / reference: " & Format$(total(1) / total(0), "0.00") & "x"
        End If
        If mEngines(2).Available And total(2) > 0# Then
            Say "  VB6-64 / reference: " & Format$(total(2) / total(0), "0.00") & "x"
        End If
    End If
End Sub

Private Function CellText(ByRef r() As Double, ByRef v() As Boolean, _
                          ByVal eng As Long, ByVal k As Long) As String
    If v(eng, k) Then
        CellText = Format$(r(eng, k), "0.000")
    Else
        CellText = "n/a"
    End If
End Function

Private Function RatioText(ByRef r() As Double, ByRef v() As Boolean, _
                           ByVal eng As Long, ByVal refIdx As Long, ByVal k As Long) As String
    If v(eng, k) And v(refIdx, k) Then
        If r(refIdx, k) > 0# Then
            RatioText = Format$(r(eng, k) / r(refIdx, k), "0.00") & "x"
            Exit Function
        End If
    End If
    RatioText = "n/a"
End Function

'--- logging / strings ---------------------------------------------------------

Private Sub OpenLog()
    On Error Resume Next
    mLog = FreeFile
    Open App.path & "\perf_results.log" For Output As #mLog
    If Err.Number <> 0 Then mLog = 0
    On Error GoTo 0
End Sub

Private Sub CloseLog()
    If mLog <> 0 Then
        Close #mLog
        mLog = 0
    End If
End Sub

Private Sub Say(ByVal s As String)
    Debug.Print s
    If mLog <> 0 Then Print #mLog, s
End Sub

Private Function PadR(ByVal s As String, ByVal n As Long) As String
    If Len(s) >= n Then
        PadR = s
    Else
        PadR = s & Space$(n - Len(s))
    End If
End Function

Private Function PadL(ByVal s As String, ByVal n As Long) As String
    If Len(s) >= n Then
        PadL = s
    Else
        PadL = Space$(n - Len(s)) & s
    End If
End Function

'--- command line / paths ------------------------------------------------------

Private Function SplitCommand(ByVal s As String) As String()
    Dim out() As String
    Dim n As Long
    Dim i As Long
    Dim ch As String
    Dim cur As String
    Dim inQ As Boolean

    ReDim out(0 To 0)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch = """" Then
            inQ = Not inQ
        ElseIf ch = " " And Not inQ Then
            If Len(cur) > 0 Then
                out(n) = cur
                cur = ""
                n = n + 1
                ReDim Preserve out(0 To n)
            End If
        Else
            cur = cur & ch
        End If
    Next i
    If Len(cur) > 0 Then out(n) = cur
    SplitCommand = out
End Function

Private Function ArgAt(ByRef a() As String, ByVal idx As Long) As String
    If UBound(a) >= idx Then ArgAt = a(idx)
End Function

Private Function PickPath(ByVal arg As String, ByVal a As String, _
                          ByVal b As String, ByVal c As String) As String
    If Len(arg) > 0 Then
        If FileExists(arg) Then
            PickPath = arg
            Exit Function
        End If
    End If
    If FileExists(a) Then
        PickPath = a
    ElseIf FileExists(b) Then
        PickPath = b
    ElseIf FileExists(c) Then
        PickPath = c
    End If
End Function

Private Function FileExists(ByVal path As String) As Boolean
    If Len(path) = 0 Then Exit Function
    On Error Resume Next
    FileExists = (Dir$(path, vbNormal) <> "")
    On Error GoTo 0
End Function

Private Function ShowPath(ByVal path As String) As String
    If Len(path) = 0 Then
        ShowPath = "(not found)"
    Else
        ShowPath = path
    End If
End Function

'===============================================================================
' Lua performance benchmark - host loader
'
' Loads a Lua DLL at runtime, resolves the small C-API subset used by the
' benchmark, and calls it through DispCallFunc (stdcall). Both the Lua4VB6
' reference DLL and the Lua548VB6 profile DLLs export the same API names, so
' one host can drive all of them without link-time name conflicts.
'===============================================================================


'--- loading -------------------------------------------------------------------

Public Function PerfLoadEngine(ByRef e As PerfEngine, ByVal dllPath As String) As Boolean
    e.Available = False
    e.Supports64 = False
    e.hLib = LoadLibraryEx(dllPath, 0, LOAD_WITH_ALTERED_SEARCH_PATH)
    If e.hLib = 0 Then Exit Function

    e.pNewState = GetProcAddress(e.hLib, "luaL_newstate")
    e.pOpenLibs = GetProcAddress(e.hLib, "luaL_openlibs")
    e.pLoadString = GetProcAddress(e.hLib, "luaL_loadstring")
    e.pPCallK = GetProcAddress(e.hLib, "lua_pcallk")
    e.pToLString = GetProcAddress(e.hLib, "lua_tolstring")
    e.pClose = GetProcAddress(e.hLib, "lua_close")
    e.pSetTop = GetProcAddress(e.hLib, "lua_settop")

    If e.pNewState = 0 Or e.pOpenLibs = 0 Or e.pLoadString = 0 Or _
       e.pPCallK = 0 Or e.pToLString = 0 Or e.pClose = 0 Or e.pSetTop = 0 Then
        FreeLibrary e.hLib
        e.hLib = 0
        Exit Function
    End If

    e.Available = True
    PerfLoadEngine = True
End Function

Public Sub PerfUnloadEngine(ByRef e As PerfEngine)
    If e.State <> 0 Then DestroyState e
    If e.hLib <> 0 Then
        FreeLibrary e.hLib
        e.hLib = 0
        e.Available = False
    End If
End Sub

'--- low-level call helpers ----------------------------------------------------

Private Function CallInt0(ByVal pfn As Long) As Long
    Dim res As LuaVariantArg
    DispCall0 pfn, CC_STDCALL, VT_I4, res
    CallInt0 = res.lo
End Function

Private Sub CallVoid1(ByVal pfn As Long, ByVal a1 As Long)
    Dim res As LuaVariantArg
    DispCall1 pfn, CC_STDCALL, VT_EMPTY, a1, res
End Sub

Private Sub CallVoid2(ByVal pfn As Long, ByVal a1 As Long, ByVal a2 As Long)
    Dim res As LuaVariantArg
    DispCall2 pfn, CC_STDCALL, VT_EMPTY, a1, a2, res
End Sub

Private Function CallInt2(ByVal pfn As Long, ByVal a1 As Long, ByVal a2 As Long) As Long
    Dim res As LuaVariantArg
    DispCall2 pfn, CC_STDCALL, VT_I4, a1, a2, res
    CallInt2 = res.lo
End Function

Private Function CallInt3(ByVal pfn As Long, ByVal a1 As Long, ByVal a2 As Long, ByVal a3 As Long) As Long
    Dim res As LuaVariantArg
    DispCall3 pfn, CC_STDCALL, VT_I4, a1, a2, a3, res
    CallInt3 = res.lo
End Function

Private Function CallInt6(ByVal pfn As Long, ByVal a1 As Long, ByVal a2 As Long, _
                          ByVal a3 As Long, ByVal a4 As Long, ByVal a5 As Long, _
                          ByVal a6 As Long) As Long
    Dim vtypes(0 To 5) As Integer
    Dim values(0 To 5) As LuaVariantArg
    Dim res As LuaVariantArg

    values(0).vt = VT_I4: values(0).lo = a1
    values(1).vt = VT_I4: values(1).lo = a2
    values(2).vt = VT_I4: values(2).lo = a3
    values(3).vt = VT_I4: values(3).lo = a4
    values(4).vt = VT_I4: values(4).lo = a5
    values(5).vt = VT_I4: values(5).lo = a6
    DispCallV pfn, CC_STDCALL, VT_I4, 6, vtypes, values, res
    CallInt6 = res.lo
End Function

'--- public API used by the benchmark ------------------------------------------

Public Function PerfNewState(ByRef e As PerfEngine) As Long
    PerfNewState = CallInt0(e.pNewState)
End Function

Public Sub PerfOpenLibs(ByRef e As PerfEngine, ByVal L As Long)
    CallVoid1 e.pOpenLibs, L
End Sub

Public Sub PerfClose(ByRef e As PerfEngine, ByVal L As Long)
    CallVoid1 e.pClose, L
End Sub

Public Sub PerfSetTop(ByRef e As PerfEngine, ByVal L As Long, ByVal idx As Long)
    CallVoid2 e.pSetTop, L, idx
End Sub

Public Function CreateState(ByRef e As PerfEngine) As Boolean
    e.State = PerfNewState(e)
    If e.State = 0 Then Exit Function
    PerfOpenLibs e, e.State
    CreateState = True
End Function

Public Sub DestroyState(ByRef e As PerfEngine)
    If e.State <> 0 Then
        PerfClose e, e.State
        e.State = 0
    End If
End Sub

Public Function PerfLoadString(ByRef e As PerfEngine, ByVal L As Long, ByVal code As String) As Long
    Dim p As Long
    p = AllocCStringA(code)
    If p = 0 Then
        PerfLoadString = -1
        Exit Function
    End If
    PerfLoadString = CallInt2(e.pLoadString, L, p)
    MemFree p
End Function

Public Function PerfPCall(ByRef e As PerfEngine, ByVal L As Long, _
                          ByVal nArgs As Long, ByVal nresults As Long) As Long
    PerfPCall = CallInt6(e.pPCallK, L, nArgs, nresults, 0, 0, 0)
End Function

Public Function PerfToString(ByRef e As PerfEngine, ByVal L As Long, _
                             ByVal idx As Long, ByRef n As Long) As Long
    PerfToString = CallInt3(e.pToLString, L, idx, VarPtr(n))
End Function

Public Function PerfLastError(ByRef e As PerfEngine, ByVal L As Long) As String
    Dim n As Long
    Dim p As Long
    p = PerfToString(e, L, -1, n)
    If p <> 0 Then
        PerfLastError = CStringA(p)
    Else
        PerfLastError = "(no error message)"
    End If
End Function

' Runs a tiny script on an existing state and checks whether math.maxinteger
' is the 64-bit maximum. The stack is cleared afterwards.
Public Function PerfProbe64OnState(ByRef e As PerfEngine, ByVal L As Long) As Boolean
    Dim st As Long
    Dim n As Long
    Dim p As Long
    Dim s As String

    If L = 0 Then Exit Function

    st = PerfLoadString(e, L, "return tostring(math.maxinteger)")
    If st = 0 Then st = PerfPCall(e, L, 0, 1)
    If st = 0 Then
        p = PerfToString(e, L, -1, n)
        If p <> 0 Then s = CStringA(p)
    End If
    PerfSetTop e, L, 0

    PerfProbe64OnState = (s = "9223372036854775807")
End Function
