Attribute VB_Name = "mMain"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Entry point and foundation self-test.
'
' Sub Main is the project startup object. With no arguments it runs the
' foundation self-test and writes selftest.log next to the executable. With
' arguments it acts as a small Lua driver:
'   Lua548VB6.exe run <script.lua> [args...]
'   Lua548VB6.exe compile <script.lua> [output.luac]
'   Lua548VB6.exe <script.lua> [output.luac]    (legacy compile form)
'
' The self-test exercises the foundation modules only (heap, layout, TValue,
' unsigned arithmetic, CRT layer, callbacks). It deliberately does not depend
' on the Lua state machine.
'===============================================================================
Option Explicit

Private Declare Function LoadLibraryA Lib "kernel32" (ByVal lpLibFileName As String) As Long
Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long

'--- command-line support -------------------------------------------------------
Private Declare Function GetStdHandle Lib "kernel32" (ByVal nStdHandle As Long) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As Long, ByVal lpBuffer As Long, _
        ByVal nNumberOfBytesToWrite As Long, ByVal lpNumberOfBytesWritten As Long, _
        ByVal lpOverlapped As Long) As Long
Private Declare Function AttachConsole Lib "kernel32" (ByVal dwProcessId As Long) As Long
Private Declare Function AllocConsole Lib "kernel32" () As Long
Private Declare Function GetConsoleMode Lib "kernel32" (ByVal hConsoleHandle As Long, _
        ByRef lpMode As Long) As Long
Private Declare Function CreateFileA Lib "kernel32" (ByVal lpFileName As String, _
        ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, _
        ByVal lpSecurityAttributes As Long, ByVal dwCreationDisposition As Long, _
        ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Private Declare Sub ExitProcess Lib "kernel32" (ByVal uExitCode As Long)

Private Const STD_INPUT_HANDLE As Long = -10
Private Const STD_OUTPUT_HANDLE As Long = -11
Private Const STD_ERROR_HANDLE As Long = -12
Private Const ATTACH_PARENT_PROCESS As Long = -1
Private Const GENERIC_WRITE As Long = &H40000000
Private Const CREATE_ALWAYS As Long = 2
Private Const FILE_ATTRIBUTE_NORMAL As Long = &H80
Private Const CLI_OK As Long = 0
Private Const CLI_ERROR As Long = 1

Public m_mmCalls As Long

Private m_pLog As String
Private m_nPass As Long
Private m_nFail As Long

' Reader state for the mZio self-test (see SelfTestReader below).
Private m_zioSrc As Long
Private m_zioPos As Long
Private m_zioLen As Long

' Writer state for the lua_dump round-trip test.
Private m_dumpBuf As Long
Private m_dumpLen As Long
Private m_dumpCap As Long

'--- diagnostics -----------------------------------------------------------------
Private Sub LogStart()
    m_pLog = App.Path & "\selftest.log"
    ' Truncate the log file.
    Dim f As Integer
    f = FreeFile
    Open m_pLog For Output As #f
    Close #f
    m_nPass = 0
    m_nFail = 0
End Sub

Private Sub Say(ByVal s As String)
    DebugWriteLine m_pLog, s
End Sub

' Diagnostic hook used by modules under construction. Appends a line to the
' self-test log even when an error unwinds through the caller.
Public Sub TraceLine(ByVal s As String)
    On Error Resume Next
    Dim f As Integer
    f = FreeFile
    Open App.Path & "\selftest.log" For Append As #f
    Print #f, "TRACE " & s
    Close #f
End Sub

Private Sub Check(ByVal name As String, ByVal ok As Boolean, ByVal detail As String)
    If ok Then
        m_nPass = m_nPass + 1
        Say "PASS  " & name
    Else
        m_nFail = m_nFail + 1
        Say "FAIL  " & name & IIf(Len(detail) > 0, "  [" & detail & "]", "")
    End If
End Sub

Private Sub CheckL(ByVal name As String, ByVal got As Long, ByVal want As Long)
    If got = want Then
        m_nPass = m_nPass + 1
        Say "PASS  " & name
    Else
        m_nFail = m_nFail + 1
        Say "FAIL  " & name & "  got=" & got & " want=" & want
    End If
End Sub

Private Sub CheckD(ByVal name As String, ByVal got As Double, ByVal want As Double)
    Dim diff As Double
    diff = Abs(got - want)
    If diff <= 1E-09 Or (got = want) Then
        m_nPass = m_nPass + 1
        Say "PASS  " & name
    Else
        m_nFail = m_nFail + 1
        Say "FAIL  " & name & "  got=" & got & " want=" & want
    End If
End Sub

'--- callback target -------------------------------------------------------------
' AddressOf requires a stdcall procedure returning a non-floating type.
Public Function SelfTestDouble(ByVal v As Long) As Long
    SelfTestDouble = v * 2
End Function

Public Function SelfTestAdd(ByVal a As Long, ByVal b As Long) As Long
    SelfTestAdd = a + b
End Function

'--- test groups -----------------------------------------------------------------
Private Sub TestHeap()
    Dim p As Long
    Dim q As Long
    Dim i As Long

    p = MemAlloc(64)
    Check "heap: MemAlloc returns a block", (p <> 0), ""
    If p = 0 Then Exit Sub

    For i = 0 To 63
        MemPutByte p + i, i
    Next i
    CheckL "heap: byte round-trip at offset 0", MemGetByte(p), 0
    CheckL "heap: byte round-trip at offset 63", MemGetByte(p + 63), 63

    q = MemRealloc(p, 128)
    Check "heap: MemRealloc returns a block", (q <> 0), ""
    If q = 0 Then
        MemFree p
        Exit Sub
    End If
    CheckL "heap: contents survive realloc", MemGetByte(q + 63), 63
    Check "heap: MemSize >= requested", (MemSize(q) >= 128), ""

    MemZero q, 128
    CheckL "heap: MemZero clears", MemGetByte(q + 63), 0
    MemFree q

    p = MemAllocZero(32)
    Check "heap: MemAllocZero returns a block", (p <> 0), ""
    If p <> 0 Then
        CheckL "heap: MemAllocZero is zeroed", MemGetByte(p + 31), 0
        MemFree p
    End If
End Sub

Private Sub TestMemoryOps()
    Dim a As Long
    Dim b As Long

    a = MemAlloc(16)
    b = MemAlloc(16)
    If a = 0 Or b = 0 Then
        MemFree a
        MemFree b
        Check "memory: blocks allocated", False, ""
        Exit Sub
    End If

    MemPutLong a, &H11223344
    MemPutLong a + 4, -7
    MemPutShort a + 8, &HABCD

    CheckL "memory: MemGetLong", MemGetLong(a), &H11223344
    CheckL "memory: MemGetLong signed", MemGetLong(a + 4), -7
    CheckL "memory: MemGetShort sign", MemGetShort(a + 8), &HFFFFABCD
    CheckL "memory: MemGetUShort", MemGetUShort(a + 8), &HABCD&

    MemFill b, &H5A, 16
    CheckL "memory: MemFill", MemGetByte(b + 15), &H5A

    CheckL "memory: MemCmp equal", MemCmp(a, a, 16), 0
    Check "memory: MemEqual", MemEqual(a, a, 16), ""
    MemPutByte b, 1
    Check "memory: MemCmp differs", (MemCmp(a, b, 16) <> 0), ""
    Check "memory: MemChr finds byte", (MemChr(b, &H5A, 16) = b + 1), ""

    MemPutDouble a, 1234.5
    CheckD "memory: MemGetDouble", MemGetDouble(a), 1234.5

    MemFree a
    MemFree b
End Sub

Private Sub TestUnsigned()
    CheckD "unsigned: U32ToDouble of -1", U32ToDouble(-1), 4294967295#
    CheckL "unsigned: DoubleToU32 of 2^32-1", DoubleToU32(4294967295#), -1
    CheckL "unsigned: U32Shr logical", U32Shr(&H80000000, 31), 1
    CheckL "unsigned: U32Shl", U32Shl(1, 31), &H80000000
    CheckL "unsigned: U32Cmp (0xFFFFFFFF > 1)", U32Cmp(-1, 1), 1
    Check "unsigned: U32Less (1 < 0xFFFFFFFF)", U32Less(1, -1), ""
    CheckL "unsigned: U32Div", U32Div(-1, 2), 2147483647
    CheckL "unsigned: U32Mod", U32Mod(10, 3), 1
    CheckL "unsigned: U32Mod high bit", U32Mod(&H80000000, 3), 2
    CheckL "unsigned: U32Mod max", U32Mod(-1, 10), 5
    CheckL "unsigned: U32Mod high bit divisor 1", U32Mod(&H80000000, 1), 0
    CheckL "unsigned: Pow2(31)", Pow2(31), &H80000000
    Check "unsigned: IsPowerOf2(1024)", IsPowerOf2(1024), ""
    Check "unsigned: IsPowerOf2(1000) is false", Not IsPowerOf2(1000), ""
    CheckL "unsigned: AlignUp(13,8)", AlignUp(13, 8), 16
    CheckL "unsigned: lmod(13,8)", lmod(13, 8), 5
End Sub

Private Sub TestLayout()
    Dim failures As Long
    Dim ok As Boolean

    ok = LayoutSelfCheck(failures)
    Check "layout: all struct invariants", ok, "failures=" & failures

    CheckL "layout: sizeof(TValue)", TV_SIZE, 16
    CheckL "layout: sizeof(lua_State)", LS_SIZE, 116
    CheckL "layout: sizeof(LX)", LX_SIZE, 120
    CheckL "layout: sizeof(global_State)", GS_SIZE, 744
    CheckL "layout: offsetof(LG,g)", LG_G, 120
    CheckL "layout: sizeof(LG)", LG_SIZE, 864

    ' ctb() adds BIT_ISCOLLECTABLE; makevariant(t,v) = t | (v << 4).
    CheckL "layout: ctb(LUA_VNIL)", ctb(LUA_VNIL), BIT_ISCOLLECTABLE
    CheckL "layout: LUA_VLCL", LUA_VLCL, 6
    CheckL "layout: ctb(LUA_VLCL)", ctb(LUA_VLCL), 70
    CheckL "layout: makevariant(LUA_TSTRING,1)", makevariant(4, 1), LUA_VLNGSTR
    CheckL "layout: LUA_VEMPTY", LUA_VEMPTY, 16
    CheckL "layout: LUA_VABSTKEY", LUA_VABSTKEY, 32
End Sub

Private Sub TestTValue()
    Dim o As Long
    Dim o2 As Long
    Dim n As Long

    o = MemAllocZero(TV_SIZE)
    o2 = MemAllocZero(TV_SIZE)
    If o = 0 Or o2 = 0 Then
        MemFree o
        MemFree o2
        Check "tvalue: allocation", False, ""
        Exit Sub
    End If

    Check "tvalue: fresh block is nil", ttisnil(o), ""

    setivalue o, -12345
    Check "tvalue: ttisinteger", ttisinteger(o), ""
    CheckL "tvalue: ivalue", ivalue(o), -12345
    CheckL "tvalue: nvalue of integer", CLng(nvalue(o)), -12345

    setfltvalue o, 2.5
    Check "tvalue: ttisfloat", ttisfloat(o), ""
    CheckD "tvalue: fltvalue", fltvalue(o), 2.5
    Check "tvalue: ttisnumber", ttisnumber(o), ""

    setbtvalue o
    Check "tvalue: true", ttistrue(o), ""
    Check "tvalue: not false", Not l_isfalse(o), ""
    setbfvalue o
    Check "tvalue: false", ttisfalse(o), ""
    Check "tvalue: l_isfalse", l_isfalse(o), ""

    setpvalue o, &H1234
    Check "tvalue: ttislightuserdata", ttislightuserdata(o), ""
    CheckL "tvalue: pvalue", pvalue(o), &H1234

    setivalue o, 7
    setobj 0, o2, o
    Check "tvalue: setobj copies tag", ttisinteger(o2), ""
    CheckL "tvalue: setobj copies value", ivalue(o2), 7

    setnilvalue o2
    Check "tvalue: setnilvalue", ttisnil(o2), ""
    setempty o2
    Check "tvalue: setempty", isempty(o2), ""

    ' Long-string length lives in TS_U.
    n = MemAllocZero(TS_CONTENTS + 8)
    If n <> 0 Then
        MemPutByte n + TS_SHRLEN, SHRLEN_LONG
        MemPutLong n + TS_U, 1234
        CheckL "tvalue: tsslen long string", tsslen(n), 1234
        MemPutByte n + TS_SHRLEN, 5
        CheckL "tvalue: tsslen short string", tsslen(n), 5
        Check "tvalue: getstr", (getstr(n) = n + TS_CONTENTS), ""
        MemFree n
    Else
        Check "tvalue: string block allocation", False, ""
    End If

    MemFree o
    MemFree o2
End Sub

Private Sub TestNodeHelpers()
    Dim t As Long
    Dim node As Long

    t = MemAllocZero(TB_SIZE)
    If t = 0 Then
        Check "node: table block allocation", False, ""
        Exit Sub
    End If

    MemPutByte t + TB_LSIZENODE, 3
    CheckL "node: sizenode(2^3)", sizenode(t), 8
    CheckL "node: twoto(4)", twoto(4), 16
    Check "node: isdummy with lastfree=0", isdummy(t), ""

    node = MemAllocZero(ND_SIZE)
    If node <> 0 Then
        MemPutByte node + ND_KEYTT, LUA_VNUMINT
        CheckL "node: keytt", keytt(node), LUA_VNUMINT
        Check "node: keyisinteger", keyisinteger(node), ""
        MemPutLong node + ND_KEYVAL, 42
        CheckL "node: keyival", keyival(node), 42
        MemFree node
    End If

    MemFree t
End Sub

Private Sub TestCRTStrings()
    Dim a As Long
    Dim b As Long
    Dim buf As Long

    a = AllocCStringA("hello")
    b = AllocCStringA("help")
    buf = MemAlloc(256)
    If a = 0 Or b = 0 Or buf = 0 Then
        Check "crt: string allocations", False, ""
    Else
        CheckL "crt: strlen", crt_strlen(a), 5
        Check "crt: strcmp different", (crt_strcmp(a, b) <> 0), ""
        Check "crt: strncmp equal prefix", (crt_strncmp(a, b, 3) = 0), ""
        Check "crt: strchr", (crt_strchr(a, Asc("l")) = a + 2), ""
        Check "crt: strrchr", (crt_strrchr(a, Asc("l")) = a + 3), ""
        Check "crt: strchr missing returns 0", (crt_strchr(a, Asc("z")) = 0), ""

        crt_strcpy buf, a
        Check "crt: strcpy", (CStringA(buf) = "hello"), CStringA(buf)

        MemPutByte buf, 0
        crt_strncpy buf, a, 3
        MemPutByte buf + 3, 0
        Check "crt: strncpy", (CStringA(buf) = "hel"), CStringA(buf)

        MemCopy buf, a, 6
        Check "crt: memchr", (crt_memchr(buf, Asc("l"), 5) = buf + 2), ""
        CheckL "crt: memcmp", crt_memcmp(buf, a, 5), 0
        crt_memset buf, Asc("x"), 4
        CheckL "crt: memset", crt_memchr(buf, Asc("x"), 5), buf
        crt_memmove buf + 1, buf, 3
        CheckL "crt: memmove", crt_memchr(buf, Asc("x"), 5), buf
    End If

    MemFree a
    MemFree b
    MemFree buf
End Sub

Private Sub TestNumbers()
    Dim p As Long
    Dim endp As Long
    Dim s As Long

    p = AllocCStringA("  3.25abc")
    If p <> 0 Then
        endp = 0
        CheckD "crt: strtod value", crt_strtod(p, VarPtr(endp)), 3.25
        CheckL "crt: strtod endptr offset", endp - p, 6
        MemFree p
    Else
        Check "crt: strtod allocation", False, ""
    End If

    p = AllocCStringA("-1.5e2z")
    If p <> 0 Then
        CheckD "crt: strtod exponent", crt_strtod(p, 0), -150#
        MemFree p
    End If

    p = AllocCStringA("0x1.8p1")
    If p <> 0 Then
        CheckD "crt: strtod hex float", crt_strtod(p, 0), 3#
        MemFree p
    End If

    p = AllocCStringA("inf")
    If p <> 0 Then
        Check "crt: strtod inf", IsInfValue(crt_strtod(p, 0)), ""
        MemFree p
    End If

    p = AllocCStringA("nan")
    If p <> 0 Then
        Check "crt: strtod nan", IsNaNValue(crt_strtod(p, 0)), ""
        MemFree p
    End If

    p = AllocCStringA("abc")
    If p <> 0 Then
        CheckD "crt: strtod no digits is 0", crt_strtod(p, 0), 0#
        MemFree p
    End If

    p = AllocCStringA("ff")
    If p <> 0 Then
        CheckL "crt: strtoul base 16", crt_strtoul(p, 0, 16), 255
        MemFree p
    End If

    p = AllocCStringA("0x10")
    If p <> 0 Then
        CheckL "crt: strtoul base 0 hex", crt_strtoul(p, 0, 0), 16
        MemFree p
    End If

    p = AllocCStringA("0755")
    If p <> 0 Then
        CheckL "crt: strtoul base 0 octal", crt_strtoul(p, 0, 0), 493
        MemFree p
    End If

    s = AllocCStringA("-42")
    If s <> 0 Then
        CheckL "crt: atoi", crt_atoi(s), -42
        MemFree s
    End If
End Sub

Private Sub TestMath()
    CheckD "math: floor(2.5)", l_floor(2.5), 2#
    CheckD "math: floor(-2.5)", l_floor(-2.5), -3#
    CheckD "math: ceil(2.1)", l_ceil(2.1), 3#
    CheckD "math: ceil(-2.1)", l_ceil(-2.1), -2#
    CheckD "math: fabs", l_fabs(-3.5), 3.5
    CheckD "math: fmod(7.5,2)", l_fmod(7.5, 2#), 1.5
    CheckD "math: fmod(-7.5,2)", l_fmod(-7.5, 2#), -1.5
    CheckD "math: pow(2,10)", l_pow(2#, 10#), 1024#
    CheckD "math: sqrt(9)", l_sqrt(9#), 3#
    Check "math: sqrt(-1) is nan", IsNaNValue(l_sqrt(-1#)), ""

    Dim ip As Double
    CheckD "math: modf(3.75) frac", l_modf(3.75, ip), 0.75
    CheckD "math: modf(3.75) int", ip, 3#
    CheckD "math: log(e)", l_log(Exp(1#)), 1#
    CheckD "math: log10(1000)", l_log10(1000#), 3#
    CheckD "math: sin(0)", l_sin(0#), 0#
    CheckD "math: cos(0)", l_cos(0#), 1#
    CheckD "math: atan2(0,1)", l_atan2(0#, 1#), 0#
    CheckD "math: asin(1)", l_asin(1#), Pi() / 2#
    CheckD "math: acos(1)", l_acos(1#), 0#
    CheckD "math: ldexp(1.5,3)", l_ldexp(1.5, 3), 12#

    Dim e As Long
    Dim m As Double
    m = l_frexp(8#, e)
    CheckD "math: frexp(8) mantissa", m, 0.5
    CheckL "math: frexp(8) exponent", e, 4

    m = l_frexp(12#, e)
    Check "math: frexp mantissa in [0.5,1)", (Abs(m) >= 0.5 And Abs(m) < 1#), ""
    CheckD "math: frexp/ldexp round-trip", l_ldexp(m, e), 12#

    Check "math: MakeInf", IsInfValue(MakeInf()), ""
    Check "math: MakeNaN", IsNaNValue(MakeNaN()), ""

    Dim iv As Long
    Check "math: numbertointeger(2.0)", lua_numbertointeger(2#, iv), ""
    CheckL "math: numbertointeger value", iv, 2
    ' The C macro truncates toward zero and only fails when the value does not
    ' fit in lua_Integer; 2.5 therefore succeeds with 2.
    Check "math: numbertointeger(2.5) truncates", lua_numbertointeger(2.5, iv), ""
    CheckL "math: numbertointeger(2.5) value", iv, 2
    Check "math: numbertointeger(1e30) fails", Not lua_numbertointeger(1E+30, iv), ""
End Sub

Private Sub TestFormatting()
    Dim buf As Long
    Dim fmt As Long
    Dim txt As String

    buf = MemAlloc(256)
    fmt = AllocCStringA("%d")
    If buf = 0 Or fmt = 0 Then
        Check "sprintf: allocations", False, ""
    Else
        crt_sprintf_i4 buf, fmt, -77
        txt = CStringA(buf)
        Check "sprintf: %d", (txt = "-77"), txt
    End If

    MemFree fmt
    fmt = AllocCStringA("%.14g")
    If buf <> 0 And fmt <> 0 Then
        crt_sprintf_r8 buf, fmt, 0.5
        txt = CStringA(buf)
        Check "sprintf: %.14g", (txt = "0.5"), txt
    End If

    MemFree fmt
    fmt = AllocCStringA("0x%08x")
    If buf <> 0 And fmt <> 0 Then
        crt_sprintf_i4 buf, fmt, &H1234
        txt = CStringA(buf)
        Check "sprintf: %08x", (txt = "0x00001234"), txt
    End If

    MemFree fmt
    fmt = AllocCStringA("%s")
    If buf <> 0 And fmt <> 0 Then
        Dim arg As Long
        arg = AllocCStringA("abc")
        crt_sprintf_i4 buf, fmt, arg
        txt = CStringA(buf)
        Check "sprintf: %s", (txt = "abc"), txt
        MemFree arg
    End If

    MemFree fmt
    fmt = AllocCStringA("%d")
    If buf <> 0 And fmt <> 0 Then
        crt_snprintf_i4 buf, 4, fmt, 123456
        Check "snprintf: truncation returns length", (crt_strlen(buf) <= 3), CStringA(buf)
    End If

    MemFree buf
    MemFree fmt
End Sub

Private Sub TestFileIO()
    Dim fpath As Long
    Dim mode As Long
    Dim f As Long
    Dim buf As Long
    Dim n As Long
    Dim data As Long

    fpath = AllocCStringA(App.Path & "\selftest.tmp")
    mode = AllocCStringA("wb")
    buf = MemAlloc(64)
    data = AllocCStringA("lua548")
    If fpath = 0 Or mode = 0 Or buf = 0 Or data = 0 Then
        Check "file: allocations", False, ""
        GoTo Done
    End If

    f = crt_fopen(fpath, mode)
    Check "file: fopen", (f <> 0), ""
    If f = 0 Then GoTo Done

    n = crt_fwrite(data, 1, 7, f)
    CheckL "file: fwrite", n, 7
    crt_fflush f
    CheckL "file: ftell", crt_ftell(f), 7
    crt_fclose f

    f = crt_fopen(fpath, AllocCStringA("rb"))
    Check "file: reopen", (f <> 0), ""
    If f <> 0 Then
        n = crt_fread(buf, 1, 7, f)
        CheckL "file: fread", n, 7
        Check "file: content", (CStringA(buf) = "lua548"), CStringA(buf)
        ' C's feof only becomes true after a read attempt hits the end.
        n = crt_fread(buf, 1, 1, f)
        CheckL "file: read past end returns 0", n, 0
        Check "file: feof after all data", (crt_feof(f) <> 0), ""
        CheckL "file: ferror clean", crt_ferror(f), 0
        crt_fclose f
    End If

    CheckL "file: remove", crt_remove(fpath), 0

Done:
    MemFree fpath
    MemFree mode
    MemFree buf
    MemFree data
End Sub

Private Sub TestTime()
    Dim now As Long
    Dim p As Long
    Dim tm As Long
    Dim buf As Long
    Dim fmt As Long
    Dim txt As String

    now = crt_time(0)
    Check "time: crt_time non-zero", (now <> 0), ""

    p = MemAlloc(4)
    If p = 0 Then
        Check "time: allocation", False, ""
        Exit Sub
    End If
    MemPutLong p, now
    tm = crt_localtime(p)
    Check "time: localtime", (tm <> 0), ""
    If tm <> 0 Then
        Check "time: tm_year plausible", (MemGetLong(tm + TM_YEAR) > 100), ""
        Check "time: tm_mon in range", (MemGetLong(tm + TM_MON) >= 0 And MemGetLong(tm + TM_MON) <= 11), ""

        buf = MemAlloc(128)
        fmt = AllocCStringA("%Y")
        If buf <> 0 And fmt <> 0 Then
            crt_strftime buf, 128, fmt, tm
            txt = CStringA(buf)
            Check "time: strftime %Y has 4 digits", (Len(txt) = 4), txt
        End If
        MemFree buf
        MemFree fmt
    End If

    Check "time: clock non-negative", (crt_clock() >= 0), ""
    MemFree p
End Sub

'--- mMem (lmem.c) ---------------------------------------------------------------
' Allocation callback used to exercise mMem without a real lua_State. It has
' the lua_Alloc signature (void *ud, void *ptr, size_t osize, size_t nsize) and
' is installed into a hand-built global_State below.
Public Function SelfTestAlloc(ByVal ud As Long, ByVal ptr As Long, ByVal osize As Long, ByVal nsize As Long) As Long
    If nsize = 0 Then
        MemFree ptr
        SelfTestAlloc = 0
    ElseIf ptr = 0 Then
        SelfTestAlloc = MemAlloc(nsize)
    Else
        SelfTestAlloc = MemRealloc(ptr, nsize)
    End If
End Function

' Builds the minimum LG/global_State that mMem and mZio need, with a real
' allocator installed. Returns the LG base; L = TestStateL(lg).
Private Function TestStateCreate() As Long
    Dim lg As Long
    lg = MemAllocZero(LG_SIZE)
    If lg = 0 Then Exit Function
    MemPutLong lg + LG_L + LX_L + LS_G, lg + LG_G
    MemPutLong lg + LG_G + GS_FREALLOC, FnPtr(AddressOf SelfTestAlloc)
    MemPutLong lg + LG_G + GS_UD, 0
    MemPutByte lg + LG_G + GS_NILVALUE + TV_TT, LUA_VNIL
    MemPutByte lg + LG_G + GS_GCSTOPEM, 0
    MemPutByte lg + LG_G + GS_CURRENTWHITE, WHITEBITS
    TestStateCreate = lg
End Function

Private Function TestStateL(ByVal lg As Long) As Long
    TestStateL = lg + LG_L + LX_L
End Function

Private Sub TestLuaMem()
    Dim lg As Long
    Dim L As Long
    Dim g As Long
    Dim sz As Long
    Dim b As Long
    Dim what As Long

    ' Minimal LG: enough of lua_State/global_State for mMem to run.
    lg = TestStateCreate()
    If lg = 0 Then
        Check "mem: state block", False, ""
        Exit Sub
    End If
    L = TestStateL(lg)
    g = lg + LG_G

    Check "mem: completestate", completestate(g), ""
    Check "mem: cantryagain", cantryagain(g), ""

    b = luaM_malloc_(L, 32, 0)
    Check "mem: luaM_malloc_ returns block", (b <> 0), ""
    CheckL "mem: GCdebt counts allocation", MemGetLong(g + GS_GCDEBT), 32
    If b <> 0 Then
        MemPutLong b, &H12345678
        b = luaM_realloc_(L, b, 32, 64)
        Check "mem: luaM_realloc_ returns block", (b <> 0), ""
        CheckL "mem: realloc preserves contents", MemGetLong(b), &H12345678
        CheckL "mem: GCdebt after realloc", MemGetLong(g + GS_GCDEBT), 64
        luaM_free_ L, b, 64
        CheckL "mem: GCdebt after free", MemGetLong(g + GS_GCDEBT), 0
    End If

    ' luaM_growaux_: MINSIZEARRAY=4, doubling, limit handling.
    what = AllocCStringA("array")
    sz = 0
    b = luaM_growaux_(L, 0, 0, VarPtr(sz), 4, 1000000, what)
    Check "mem: growaux allocates", (b <> 0), ""
    CheckL "mem: growaux minimum size", sz, 4
    b = luaM_growaux_(L, b, 3, VarPtr(sz), 4, 1000000, what)
    CheckL "mem: growaux keeps size when element fits", sz, 4
    b = luaM_growaux_(L, b, 4, VarPtr(sz), 4, 1000000, what)
    CheckL "mem: growaux doubles", sz, 8
    b = luaM_shrinkvector_(L, b, VarPtr(sz), 3, 4)
    Check "mem: shrinkvector returns block", (b <> 0), ""
    CheckL "mem: shrinkvector size", sz, 3
    luaM_freearray L, b, sz, 4
    MemFree what

    CheckL "mem: luaM_limitN in range", luaM_limitN(100, 4), 100
    Check "mem: testsize rejects 2^31-1", luaM_testsize(&H7FFFFFFF, 2), ""
    Check "mem: testsize accepts small", Not luaM_testsize(1000, 4), ""

    MemFree lg
End Sub

'--- mZio (lzio.c) ---------------------------------------------------------------
' Reader callback with the lua_Reader signature; serves a fixed buffer in
' chunks of at most 3 bytes to force luaZ_fill refills.
Public Function SelfTestReader(ByVal L As Long, ByVal ud As Long, ByVal szPtr As Long) As Long
    Dim n As Long
    n = m_zioLen - m_zioPos
    If n <= 0 Then
        MemPutLong szPtr, 0
        SelfTestReader = 0
        Exit Function
    End If
    If n > 3 Then n = 3
    MemPutLong szPtr, n
    SelfTestReader = m_zioSrc + m_zioPos
    m_zioPos = m_zioPos + n
End Function

Private Sub TestZio()
    Dim lg As Long
    Dim L As Long
    Dim z As Long
    Dim mb As Long
    Dim src As Long
    Dim buf As Long

    lg = TestStateCreate()
    If lg = 0 Then
        Check "zio: state block", False, ""
        Exit Sub
    End If
    L = TestStateL(lg)

    src = AllocCStringA("abcdefgh")
    m_zioSrc = src
    m_zioPos = 0
    m_zioLen = 8
    z = MemAllocZero(Z_SIZE)
    buf = MemAllocZero(8)
    If z = 0 Or buf = 0 Then
        Check "zio: allocations", False, ""
    Else
        luaZ_init L, z, FnPtr(AddressOf SelfTestReader), 0
        CheckL "zio: zgetc first", zgetc(z), Asc("a")
        CheckL "zio: zgetc second", zgetc(z), Asc("b")
        CheckL "zio: zgetc third", zgetc(z), Asc("c")
        CheckL "zio: zgetc fourth (refill)", zgetc(z), Asc("d")
        CheckL "zio: read 4 returns 0", luaZ_read(z, buf, 4), 0
        Check "zio: read content", (CStringA(buf) = "efgh"), CStringA(buf)
        CheckL "zio: read past end returns missing", luaZ_read(z, buf, 3), 3
        CheckL "zio: zgetc at end", zgetc(z), EOZ
    End If

    ' Mbuffer accessors (lzio.h). resize needs the allocator in L.
    mb = MemAllocZero(MB_SIZE)
    If mb <> 0 Then
        luaZ_initbuffer L, mb
        CheckL "zio: buffer initially empty", luaZ_bufflen(mb), 0
        luaZ_resizebuffer L, mb, 16
        CheckL "zio: resize sets size", luaZ_sizebuffer(mb), 16
        Check "zio: resize allocates", (luaZ_buffer(mb) <> 0), ""
        If luaZ_buffer(mb) <> 0 Then
            MemPutByte luaZ_buffer(mb), Asc("x")
            MemPutLong mb + MB_N, 1
            CheckL "zio: bufflen", luaZ_bufflen(mb), 1
            luaZ_buffremove mb, 1
            CheckL "zio: buffremove", luaZ_bufflen(mb), 0
            luaZ_resetbuffer mb
        End If
        luaZ_freebuffer L, mb
        CheckL "zio: freebuffer size 0", luaZ_sizebuffer(mb), 0
        CheckL "zio: freebuffer pointer 0", luaZ_buffer(mb), 0
        MemFree mb
    End If

    MemFree buf
    MemFree z
    MemFree src
    MemFree lg
End Sub

Private Sub TestCtype()
    CtypeInit
    Check "ctype: lisdigit('5')", lisdigit(Asc("5")), ""
    Check "ctype: lisdigit('a') false", Not lisdigit(Asc("a")), ""
    Check "ctype: lislalpha('_')", lislalpha(Asc("_")), ""
    Check "ctype: lislalpha('A')", lislalpha(Asc("A")), ""
    Check "ctype: lislalpha('0') false", Not lislalpha(Asc("0")), ""
    Check "ctype: lislalnum('9')", lislalnum(Asc("9")), ""
    Check "ctype: lislalnum(' ') false", Not lislalnum(Asc(" ")), ""
    Check "ctype: lisspace(TAB)", lisspace(9), ""
    Check "ctype: lisspace('x') false", Not lisspace(Asc("x")), ""
    Check "ctype: lisprint(' ')", lisprint(Asc(" ")), ""
    Check "ctype: lisprint(NUL) false", Not lisprint(0), ""
    Check "ctype: lisxdigit('F')", lisxdigit(Asc("F")), ""
    Check "ctype: lisxdigit('g') false", Not lisxdigit(Asc("g")), ""
    CheckL "ctype: ltolower('A')", ltolower(Asc("A")), Asc("a")
    CheckL "ctype: ltolower('.')", ltolower(Asc(".")), Asc(".")
    Check "ctype: EOZ is not alpha", Not lislalpha(EOZ), ""
    Check "ctype: EOZ is not print", Not lisprint(EOZ), ""
End Sub

'--- mOpCodes (lopcodes.c) ------------------------------------------------------
Private Sub TestOpCodes()
    Dim i As Long

    OpCodesInit
    CheckL "opcodes: NUM_OPCODES", NUM_OPCODES, 83
    Check "opcodes: name 0", (OpName(OP_MOVE) = "MOVE"), OpName(OP_MOVE)
    Check "opcodes: name 82", (OpName(OP_EXTRAARG) = "EXTRAARG"), OpName(OP_EXTRAARG)
    Check "opcodes: name out of range", (OpName(NUM_OPCODES) = ""), ""

    CheckL "opcodes: getOpMode MOVE", getOpMode(OP_MOVE), iABC
    CheckL "opcodes: getOpMode LOADI", getOpMode(OP_LOADI), iAsBx
    CheckL "opcodes: getOpMode LOADK", getOpMode(OP_LOADK), iABx
    CheckL "opcodes: getOpMode EXTRAARG", getOpMode(OP_EXTRAARG), iAx

    Check "opcodes: testAMode MOVE", testAMode(OP_MOVE), ""
    Check "opcodes: testAMode SETUPVAL is false", Not testAMode(OP_SETUPVAL), ""
    Check "opcodes: testTMode EQ", testTMode(OP_EQ), ""
    Check "opcodes: testMMMode MMBIN", testMMMode(OP_MMBIN), ""
    Check "opcodes: testITMode CALL", testITMode(OP_CALL), ""
    Check "opcodes: testOTMode CALL", testOTMode(OP_CALL), ""

    CheckL "opcodes: MASK1(7,0)", MASK1(7, 0), 127
    CheckL "opcodes: MASK0(7,0)", MASK0(7, 0), &HFFFFFF80
    CheckL "opcodes: MASK1(8,24)", MASK1(8, 24), &HFF000000

    ' iABC round trip.
    i = CREATE_ABCk(OP_ADD, 1, 2, 3, 1)
    CheckL "opcodes: ABC opcode", GET_OPCODE(i), OP_ADD
    CheckL "opcodes: ABC A", GETARG_A(i), 1
    CheckL "opcodes: ABC B", GETARG_B(i), 2
    CheckL "opcodes: ABC C", GETARG_C(i), 3
    CheckL "opcodes: ABC k", GETARG_k(i), 1
    SETARG_A i, 200
    CheckL "opcodes: SETARG_A", GETARG_A(i), 200
    SETARG_k i, 0
    CheckL "opcodes: SETARG_k", GETARG_k(i), 0
    SETARG_sBx i, -100
    ' the same field is shared by all formats; sBx just reinterprets Bx.
    CheckL "opcodes: SETARG_sBx", GETARG_sBx(i), -100

    ' iABx round trip.
    i = CREATE_ABx(OP_LOADK, 4, 70000)
    CheckL "opcodes: ABx opcode", GET_OPCODE(i), OP_LOADK
    CheckL "opcodes: ABx A", GETARG_A(i), 4
    CheckL "opcodes: ABx Bx", GETARG_Bx(i), 70000
    CheckL "opcodes: ABx sBx", GETARG_sBx(i), 70000 - OFFSET_sBx

    ' iAx round trip (largest field).
    i = CREATE_Ax(OP_EXTRAARG, MAXARG_Ax)
    CheckL "opcodes: Ax opcode", GET_OPCODE(i), OP_EXTRAARG
    CheckL "opcodes: Ax value", GETARG_Ax(i), MAXARG_Ax

    ' isJ round trip, including a negative signed jump. CREATE_sJ, like the C
    ' macro, expects the biased encoding; SETARG_sJ applies OFFSET_sJ. Lua only
    ' emits k == 0 for isJ (the k bit overlaps the 25-bit sJ field), so the
    ' test follows the same usage.
    i = CREATE_sJ(OP_JMP, 0, 0)
    SETARG_sJ i, -3
    CheckL "opcodes: sJ opcode", GET_OPCODE(i), OP_JMP
    CheckL "opcodes: sJ value", GETARG_sJ(i), -3

    ' isOT / isIT.
    i = CREATE_ABCk(OP_CALL, 0, 0, 0, 0)
    Check "opcodes: isOT CALL C=0", isOT(i), ""
    Check "opcodes: isIT CALL B=0", isIT(i), ""
    i = CREATE_ABCk(OP_CALL, 0, 2, 1, 0)
    Check "opcodes: isOT CALL C=1 is false", Not isOT(i), ""
    Check "opcodes: isIT CALL B=2 is false", Not isIT(i), ""
    i = CREATE_ABCk(OP_TAILCALL, 0, 0, 5, 0)
    Check "opcodes: isOT TAILCALL always", isOT(i), ""

    CheckL "opcodes: int2sC", int2sC(0), OFFSET_sC
    CheckL "opcodes: sC2int", sC2int(OFFSET_sC), 0
    CheckL "opcodes: OFFSET_sBx", OFFSET_sBx, 65535
    CheckL "opcodes: OFFSET_sJ", OFFSET_sJ, 16777215
End Sub

'--- mObjectLib (lobject.c) -----------------------------------------------------
Private Sub TestObjectLib()
    Dim tv As Long
    Dim x As Long
    Dim y As Long
    Dim z As Long
    Dim src As Long
    Dim buf As Long

    CheckL "object: ceillog2(1)", luaO_ceillog2(1), 0
    CheckL "object: ceillog2(2)", luaO_ceillog2(2), 1
    CheckL "object: ceillog2(3)", luaO_ceillog2(3), 2
    CheckL "object: ceillog2(256)", luaO_ceillog2(256), 8
    CheckL "object: ceillog2(257)", luaO_ceillog2(257), 9

    CheckL "object: hexavalue '0'", luaO_hexavalue(Asc("0")), 0
    CheckL "object: hexavalue 'a'", luaO_hexavalue(Asc("a")), 10
    CheckL "object: hexavalue 'F'", luaO_hexavalue(Asc("F")), 15

    ' 32-bit wrapping helpers.
    CheckL "w32: AddW32 overflow", AddW32(&H7FFFFFFF, 1), &H80000000
    CheckL "w32: SubW32 wrap", SubW32(&H80000000, 1), &H7FFFFFFF
    CheckL "w32: MulW32 wrap", MulW32(&H10000, &H10000), 0
    CheckL "w32: MulW32 negative", MulW32(-3, 7), -21
    CheckL "w32: MulW32 0xFFFF", MulW32(&HFFFF&, &HFFFF&), &HFFFE0001
    CheckL "w32: NegW32 minint", NegW32(&H80000000), &H80000000
    CheckL "w32: Sar32 -8 >> 1", Sar32(-8, 1), -4
    CheckL "w32: Sar32 8 >> 2", Sar32(8, 2), 2

    tv = MemAllocZero(TV_SIZE)
    x = MemAllocZero(TV_SIZE)
    y = MemAllocZero(TV_SIZE)
    z = MemAllocZero(TV_SIZE)
    If tv = 0 Or x = 0 Or y = 0 Or z = 0 Then
        Check "object: allocation", False, ""
        Exit Sub
    End If

    '--- luaO_str2num ----------------------------------------------------------
    src = AllocCStringA("123")
    CheckL "object: str2num(123) size", luaO_str2num(src, tv), 4
    Check "object: str2num(123) is integer", ttisinteger(tv), ""
    CheckL "object: str2num(123) value", ivalue(tv), 123
    MemFree src

    src = AllocCStringA("  -42  ")
    CheckL "object: str2num(-42) size", luaO_str2num(src, tv), 8
    CheckL "object: str2num(-42) value", ivalue(tv), -42
    MemFree src

    src = AllocCStringA("0x1F")
    CheckL "object: str2num(0x1F) size", luaO_str2num(src, tv), 5
    CheckL "object: str2num(0x1F) value", ivalue(tv), 31
    MemFree src

    src = AllocCStringA("0x7FFFFFFF")
    CheckL "object: str2num(0x7FFFFFFF) size", luaO_str2num(src, tv), 11
    CheckL "object: str2num(0x7FFFFFFF) value", ivalue(tv), LUA_MAXINTEGER
    MemFree src

    src = AllocCStringA("0x80000000")
    CheckL "object: str2num(0x80000000) size", luaO_str2num(src, tv), 11
    CheckL "object: str2num(0x80000000) value", ivalue(tv), LUA_MININTEGER
    MemFree src

    src = AllocCStringA("2147483647")
    CheckL "object: str2num(maxint) size", luaO_str2num(src, tv), 11
    CheckL "object: str2num(maxint) value", ivalue(tv), LUA_MAXINTEGER
    MemFree src

    src = AllocCStringA("-2147483648")
    CheckL "object: str2num(minint) size", luaO_str2num(src, tv), 12
    CheckL "object: str2num(minint) value", ivalue(tv), LUA_MININTEGER
    MemFree src

    ' 2147483648 fits the 64-bit lua_Integer, so it stays an integer.
    src = AllocCStringA("2147483648")
    CheckL "object: str2num(2^31) size", luaO_str2num(src, tv), 11
    Check "object: str2num(2^31) is integer", ttisinteger(tv), ""
    CheckI64 "object: str2num(2^31) value", ivalue64(tv), I64From(&H80000000, 0)
    MemFree src

    src = AllocCStringA("2.5")
    CheckL "object: str2num(2.5) size", luaO_str2num(src, tv), 4
    Check "object: str2num(2.5) is float", ttisfloat(tv), ""
    CheckD "object: str2num(2.5) value", fltvalue(tv), 2.5
    MemFree src

    src = AllocCStringA("0x1p4")
    CheckL "object: str2num(0x1p4) size", luaO_str2num(src, tv), 6
    CheckD "object: str2num(0x1p4) value", fltvalue(tv), 16#
    MemFree src

    src = AllocCStringA("0x1.8p1")
    CheckL "object: str2num(0x1.8p1) size", luaO_str2num(src, tv), 8
    CheckD "object: str2num(0x1.8p1) value", fltvalue(tv), 3#
    MemFree src

    src = AllocCStringA("nan")
    CheckL "object: str2num(nan) rejected", luaO_str2num(src, tv), 0
    MemFree src

    src = AllocCStringA("1e")
    CheckL "object: str2num(1e) rejected", luaO_str2num(src, tv), 0
    MemFree src

    src = AllocCStringA("0x")
    CheckL "object: str2num(0x) rejected", luaO_str2num(src, tv), 0
    MemFree src

    '--- luaO_rawarith ---------------------------------------------------------
    setivalue x, 7
    setivalue y, 3
    Check "object: rawarith add ok", luaO_rawarith(0, LUA_OPADD, x, y, z), ""
    CheckL "object: 7+3", ivalue(z), 10

    luaO_rawarith 0, LUA_OPIDIV, x, y, z
    CheckL "object: 7//3", ivalue(z), 2
    luaO_rawarith 0, LUA_OPMOD, x, y, z
    CheckL "object: 7%3", ivalue(z), 1

    setivalue x, -7
    luaO_rawarith 0, LUA_OPIDIV, x, y, z
    CheckL "object: -7//3", ivalue(z), -3
    luaO_rawarith 0, LUA_OPMOD, x, y, z
    CheckL "object: -7%3", ivalue(z), 2

    setivalue x, 7
    setivalue y, -3
    luaO_rawarith 0, LUA_OPIDIV, x, y, z
    CheckL "object: 7//-3", ivalue(z), -3
    luaO_rawarith 0, LUA_OPMOD, x, y, z
    CheckL "object: 7%-3", ivalue(z), -2

    ' Division always produces a float; integer division stays integer.
    setivalue x, 7
    setivalue y, 2
    luaO_rawarith 0, LUA_OPDIV, x, y, z
    Check "object: 7/2 is float", ttisfloat(z), ""
    CheckD "object: 7/2", fltvalue(z), 3.5
    luaO_rawarith 0, LUA_OPIDIV, x, y, z
    CheckL "object: 7//2", ivalue(z), 3

    ' 2147483647 + 1 wraps like C.
    setivalue x, LUA_MAXINTEGER
    setivalue y, 1
    luaO_rawarith 0, LUA_OPADD, x, y, z
    CheckL "object: maxint+1 wraps", ivalue(z), LUA_MININTEGER

    ' Shifts (right shift is arithmetic).
    setivalue x, 1
    setivalue y, 4
    luaO_rawarith 0, LUA_OPSHL, x, y, z
    CheckL "object: 1<<4", ivalue(z), 16
    setivalue x, -8
    setivalue y, 1
    luaO_rawarith 0, LUA_OPSHR, x, y, z
    CheckL "object: -8>>1", ivalue(z), -4

    ' Integer-only bitwise operators reject floats.
    setfltvalue x, 1.5
    setivalue y, 1
    Check "object: band rejects float", Not luaO_rawarith(0, LUA_OPBAND, x, y, z), ""

    '--- luaO_utf8esc ----------------------------------------------------------
    buf = MemAllocZero(UTF8BUFFSZ)
    If buf <> 0 Then
        CheckL "utf8: ascii length", luaO_utf8esc(buf, Asc("A")), 1
        CheckL "utf8: ascii byte", MemGetByte(buf + UTF8BUFFSZ - 1), Asc("A")
        CheckL "utf8: U+0080 length", luaO_utf8esc(buf, &H80&), 2
        CheckL "utf8: U+0080 byte 0", MemGetByte(buf + UTF8BUFFSZ - 2), &HC2
        CheckL "utf8: U+0080 byte 1", MemGetByte(buf + UTF8BUFFSZ - 1), &H80
        CheckL "utf8: U+20AC length", luaO_utf8esc(buf, &H20AC&), 3
        CheckL "utf8: U+20AC byte 0", MemGetByte(buf + UTF8BUFFSZ - 3), &HE2
        CheckL "utf8: U+20AC byte 1", MemGetByte(buf + UTF8BUFFSZ - 2), &H82
        CheckL "utf8: U+20AC byte 2", MemGetByte(buf + UTF8BUFFSZ - 1), &HAC
        MemFree buf
    End If

    '--- luaO_chunkid ----------------------------------------------------------
    buf = MemAllocZero(LUA_IDSIZE + 8)
    If buf <> 0 Then
        src = AllocCStringA("=hello")
        luaO_chunkid buf, src, 6
        Check "chunkid: literal", (CStringA(buf) = "hello"), CStringA(buf)
        MemFree src

        src = AllocCStringA("@file.lua")
        luaO_chunkid buf, src, 9
        Check "chunkid: file", (CStringA(buf) = "file.lua"), CStringA(buf)
        MemFree src

        src = AllocCStringA("abc")
        luaO_chunkid buf, src, 3
        Check "chunkid: one-line string", (CStringA(buf) = "[string ""abc""]"), CStringA(buf)
        MemFree src

        src = AllocCStringA("x=1" & Chr(10) & "y=2")
        luaO_chunkid buf, src, 7
        Check "chunkid: newline", (CStringA(buf) = "[string ""x=1...""]"), CStringA(buf)
        MemFree src
        MemFree buf
    End If

    MemFree z
    MemFree y
    MemFree x
    MemFree tv
End Sub

'--- mString (lstring.c) --------------------------------------------------------
Private Sub TestLuaString()
    Dim lg As Long
    Dim L As Long
    Dim g As Long
    Dim a As Long
    Dim b As Long
    Dim c As Long
    Dim d As Long
    Dim p As Long
    Dim q As Long
    Dim u As Long
    Dim h1 As Long
    Dim h2 As Long
    Dim i As Long
    Dim j As Long
    Dim ts As Long
    Dim ok As Boolean

    lg = TestStateCreate()
    If lg = 0 Then
        Check "string: state", False, ""
        Exit Sub
    End If
    L = TestStateL(lg)
    g = lg + LG_G

    luaS_init L
    CheckL "string: table size", MemGetLong(g + GS_STRT_SIZE), 128
    CheckL "string: nuse after init", MemGetLong(g + GS_STRT_NUSE), 1
    Check "string: memerrmsg text", _
          (CStringA(getstr(MemGetLong(g + GS_MEMERRMSG))) = "not enough memory"), _
          CStringA(getstr(MemGetLong(g + GS_MEMERRMSG)))
    Check "string: memerrmsg fixed", _
          (MemGetLong(g + GS_FIXEDGC) = MemGetLong(g + GS_MEMERRMSG)), ""

    p = AllocCStringA("hello")
    a = luaS_newlstr(L, p, 5)
    Check "string: newlstr returns object", (a <> 0), ""
    Check "string: short tag", (MemGetByte(a + TS_TT) = LUA_VSHRSTR), ""
    CheckL "string: short length", MemGetByte(a + TS_SHRLEN), 5
    Check "string: contents", (CStringA(a + TS_CONTENTS) = "hello"), CStringA(a + TS_CONTENTS)
    CheckL "string: nuse", MemGetLong(g + GS_STRT_NUSE), 2

    b = luaS_newlstr(L, p, 5)
    Check "string: short string interned", (a = b), ""
    CheckL "string: nuse after interning", MemGetLong(g + GS_STRT_NUSE), 2

    CheckL "string: hash is stable", luaS_hash(p, 5, 42), luaS_hash(p, 5, 42)
    Check "string: seed changes hash", _
          (luaS_hash(p, 5, 42) <> luaS_hash(p, 5, 43)), ""

    ' long strings are not interned.
    q = AllocCStringA("0123456789012345678901234567890123456789X")  ' 41 chars
    c = luaS_newlstr(L, q, 41)
    Check "string: long tag", (MemGetByte(c + TS_TT) = LUA_VLNGSTR), ""
    CheckL "string: long lnglen", MemGetLong(c + TS_U), 41
    CheckL "string: long shrlen marker", MemGetByte(c + TS_SHRLEN), &HFF
    Check "string: long contents", (CStringA(c + TS_CONTENTS) = CStringA(q)), CStringA(c + TS_CONTENTS)
    CheckL "string: long hash not cached", MemGetByte(c + TS_EXTRA), 0
    h1 = luaS_hashlongstr(c)
    CheckL "string: hashlongstr sets extra", MemGetByte(c + TS_EXTRA), 1
    h2 = luaS_hashlongstr(c)
    CheckL "string: hashlongstr stable", h2, h1

    d = luaS_newlstr(L, q, 41)
    Check "string: long string not interned", (d <> c), ""
    Check "string: eqlngstr same object", luaS_eqlngstr(c, c), ""
    Check "string: eqlngstr equal contents", luaS_eqlngstr(c, d), ""

    ' luaS_new uses the API cache.
    h1 = luaS_new(L, p)
    Check "string: luaS_new finds existing", (h1 = a), ""
    h2 = luaS_new(L, p)
    Check "string: luaS_new cache hit", (h2 = h1), ""

    ' luaS_remove unlinks a short string from the table.
    luaS_remove L, a
    CheckL "string: nuse after remove", MemGetLong(g + GS_STRT_NUSE), 1
    b = luaS_newlstr(L, p, 5)
    Check "string: re-created after remove", (b <> a), ""
    CheckL "string: nuse after re-create", MemGetLong(g + GS_STRT_NUSE), 2

    ' luaS_resize keeps the table usable.
    luaS_resize L, 16
    CheckL "string: resize size", MemGetLong(g + GS_STRT_SIZE), 16
    b = luaS_newlstr(L, p, 5)
    Check "string: lookup after resize", (b <> 0), ""

    ' luaS_clearcache replaces white entries with memerrmsg.
    luaS_clearcache g
    ok = True
    For i = 0 To 52
        For j = 0 To 1
            ts = MemGetLong(g + GS_STRCACHE + i * GS_STRCACHE_STRIDE + j * 4)
            If iswhite(ts) Then ok = False
        Next j
    Next i
    Check "string: clearcache leaves no white entry", ok, ""

    ' luaS_newudata.
    u = luaS_newudata(L, 8, 0)
    Check "string: newudata", (u <> 0), ""
    CheckL "string: udata len", MemGetLong(u + UD_LEN), 8
    CheckL "string: udata nuvalue 0", MemGetUShort(u + UD_NUVALUE), 0
    CheckL "string: udatamemoffset(0)", udatamemoffset(0), 24
    u = luaS_newudata(L, 4, 2)
    CheckL "string: udata nuvalue 2", MemGetUShort(u + UD_NUVALUE), 2
    Check "string: first user value nil", ttisnil(u + UD_UV), ""
    Check "string: second user value nil", ttisnil(u + UD_UV + UD_UV_SIZE), ""
    CheckL "string: udatamemoffset(2)", udatamemoffset(2), 56

    MemFree q
    MemFree p
    MemFree lg
End Sub

'--- mFunc (lfunc.c) ------------------------------------------------------------
Private Sub TestFunc()
    Dim lg As Long
    Dim L As Long
    Dim g As Long
    Dim cc As Long
    Dim cl As Long
    Dim f As Long
    Dim uv As Long
    Dim uv2 As Long
    Dim stk As Long
    Dim locvars As Long
    Dim s1 As Long
    Dim s2 As Long
    Dim p1 As Long
    Dim p2 As Long

    lg = TestStateCreate()
    If lg = 0 Then
        Check "func: state", False, ""
        Exit Sub
    End If
    L = TestStateL(lg)
    g = lg + LG_G
    luaS_init L

    cc = luaF_newCclosure(L, 2)
    Check "func: newCclosure", (cc <> 0), ""
    CheckL "func: C closure tag", MemGetByte(cc + CC_TT), LUA_VCCL
    CheckL "func: C closure nupvalues", MemGetByte(cc + CC_NUPVALUES), 2
    CheckL "func: sizeCclosure(2)", sizeCclosure(2), 48
    CheckL "func: sizeVBclosure(2)", sizeVBclosure(2), 48

    cl = luaF_newLclosure(L, 3)
    Check "func: newLclosure", (cl <> 0), ""
    CheckL "func: L closure tag", MemGetByte(cl + LC_TT), LUA_VLCL
    CheckL "func: L closure nupvalues", MemGetByte(cl + LC_NUPVALUES), 3
    Check "func: L closure p null", (MemGetLong(cl + LC_P) = 0), ""
    Check "func: L closure upvals null", (MemGetLong(cl + LC_UPVALS) = 0), ""
    CheckL "func: sizeLclosure(3)", sizeLclosure(3), 28

    luaF_initupvals L, cl
    uv = MemGetLong(cl + LC_UPVALS)
    Check "func: initupvals allocates", (uv <> 0), ""
    CheckL "func: closed upvalue points at own value", MemGetLong(uv + UV_V), uv + UV_VALUE
    Check "func: closed upvalue is nil", ttisnil(uv + UV_VALUE), ""
    Check "func: third upvalue set", (MemGetLong(cl + LC_UPVALS + 8) <> 0), ""

    f = luaF_newproto(L)
    Check "func: newproto", (f <> 0), ""
    CheckL "func: proto tag", MemGetByte(f + P_TT), LUA_VPROTO
    CheckL "func: proto sizecode", MemGetLong(f + P_SIZECODE), 0
    Check "func: proto code null", (MemGetLong(f + P_CODE) = 0), ""
    CheckL "func: proto numparams", MemGetByte(f + P_NUMPARAMS), 0

    ' LocVar debug information.
    locvars = luaM_newvector(L, 2, LV_SIZE)
    p1 = AllocCStringA("alpha")
    p2 = AllocCStringA("beta")
    s1 = luaS_newlstr(L, p1, 5)
    s2 = luaS_newlstr(L, p2, 4)
    MemPutLong locvars + LV_VARNAME, s1
    MemPutLong locvars + LV_STARTPC, 0
    MemPutLong locvars + LV_ENDPC, 10
    MemPutLong locvars + LV_SIZE + LV_VARNAME, s2
    MemPutLong locvars + LV_SIZE + LV_STARTPC, 2
    MemPutLong locvars + LV_SIZE + LV_ENDPC, 20
    MemPutLong f + P_LOCVARS, locvars
    MemPutLong f + P_SIZELOCVARS, 2

    Check "func: localname 1", (CStringA(luaF_getlocalname(f, 1, 5)) = "alpha"), CStringA(luaF_getlocalname(f, 1, 5))
    Check "func: localname 2", (CStringA(luaF_getlocalname(f, 2, 5)) = "beta"), CStringA(luaF_getlocalname(f, 2, 5))
    Check "func: localname 2 inactive", (luaF_getlocalname(f, 2, 1) = 0), ""
    Check "func: localname missing", (luaF_getlocalname(f, 3, 5) = 0), ""
    luaF_freeproto L, f

    ' Open/closed upvalues.
    MemPutLong L + LS_TWUPS, L              ' as lua_newstate does
    MemPutLong L + LS_OPENUPVAL, 0
    MemPutLong g + GS_TWUPS, 0
    stk = MemAllocZero(TV_SIZE * 4)
    MemPutLong L + LS_STACK, stk
    MemPutLong L + LS_TOP, stk + TV_SIZE
    setivalue stk + TV_SIZE, 42

    uv = luaF_findupval(L, stk + TV_SIZE)
    Check "func: findupval creates", (uv <> 0), ""
    CheckL "func: openupval head", MemGetLong(L + LS_OPENUPVAL), uv
    CheckL "func: open upvalue points into stack", MemGetLong(uv + UV_V), stk + TV_SIZE
    uv2 = luaF_findupval(L, stk + TV_SIZE)
    Check "func: findupval reuses", (uv2 = uv), ""
    CheckL "func: thread removed from twups", MemGetLong(L + LS_TWUPS), 0
    CheckL "func: g.twups points at thread", MemGetLong(g + GS_TWUPS), L

    luaF_closeupval L, stk + TV_SIZE
    CheckL "func: openupval cleared", MemGetLong(L + LS_OPENUPVAL), 0
    CheckL "func: closed value moved", ivalue(uv + UV_VALUE), 42
    CheckL "func: upvalue now closed", MemGetLong(uv + UV_V), uv + UV_VALUE

    MemFree stk
    MemFree p2
    MemFree p1
    MemFree lg
End Sub

'--- mTable (ltable.c) ----------------------------------------------------------
Private Sub TestTable()
    Dim lg As Long
    Dim L As Long
    Dim t As Long
    Dim k As Long
    Dim v As Long
    Dim p As Long
    Dim stk As Long
    Dim s As Long
    Dim sp As Long

    lg = TestStateCreate()
    If lg = 0 Then
        Check "table: state", False, ""
        Exit Sub
    End If
    L = TestStateL(lg)
    TableInit
    luaS_init L

    t = luaH_new(L)
    Check "table: new", (t <> 0), ""
    CheckL "table: tag", MemGetByte(t + TB_TT), LUA_VTABLE
    CheckL "table: flags", MemGetByte(t + TB_FLAGS), MASKFLAGSTest()
    Check "table: starts empty", isdummy(t), ""
    CheckL "table: alimit", MemGetLong(t + TB_ALIMIT), 0
    Check "table: array null", (MemGetLong(t + TB_ARRAY) = 0), ""

    k = MemAllocZero(TV_SIZE)
    v = MemAllocZero(TV_SIZE)
    stk = MemAllocZero(TV_SIZE * 2)

    setivalue v, 42
    luaH_setint L, t, 1, v
    CheckL "table: getint(1)", ivalue(luaH_getint(t, 1)), 42

    setivalue v, 99
    luaH_setint L, t, 2, v
    CheckL "table: getint(2)", ivalue(luaH_getint(t, 2)), 99
    Check "table: missing int is absent", isabstkey(luaH_getint(t, 3)), ""
    CheckL "table: realasize", luaH_realasize(t), 2
    CheckL "table: getn before hash", luaH_getn(t), 2

    ' String key (forces a hash part).
    sp = AllocCStringA("hello")
    s = luaS_newlstr(L, sp, 5)
    setsvalue L, k, s
    setivalue v, 7
    luaH_set L, t, k, v
    CheckL "table: get string", ivalue(luaH_get(t, k)), 7
    CheckL "table: getshortstr", ivalue(luaH_getshortstr(t, s)), 7
    Check "table: hash part exists", Not isdummy(t), ""
    CheckL "table: getn after hash", luaH_getn(t), 2

    ' Traversal: array entries first, then the hash entry.
    setnilvalue stk
    CheckL "table: next returns 1", luaH_next(L, t, stk), 1
    CheckL "table: next key 1", ivalue(stk), 1
    CheckL "table: next value 1", ivalue(stk + TV_SIZE), 42

    CheckL "table: next returns 2", luaH_next(L, t, stk), 1
    CheckL "table: next key 2", ivalue(stk), 2
    CheckL "table: next value 2", ivalue(stk + TV_SIZE), 99

    CheckL "table: next returns 3", luaH_next(L, t, stk), 1
    Check "table: next key is string", ttisstring(stk), ""
    Check "table: next key text", (CStringA(getstr(tsvalue(stk))) = "hello"), CStringA(getstr(tsvalue(stk)))
    CheckL "table: next value 3", ivalue(stk + TV_SIZE), 7

    CheckL "table: next end", luaH_next(L, t, stk), 0

    ' Resize the array part.
    luaH_resizearray L, t, 8
    CheckL "table: resizearray alimit", MemGetLong(t + TB_ALIMIT), 8
    CheckL "table: resizearray realasize", luaH_realasize(t), 8
    Check "table: new slot empty", isempty(luaH_getint(t, 8)), ""
    setivalue v, 77
    luaH_setint L, t, 8, v
    CheckL "table: set after resize", ivalue(luaH_getint(t, 8)), 77
    CheckL "table: getn after resize", luaH_getn(t), 8

    ' A float index with an integral value uses the integer path.
    setfltvalue k, 3#
    setivalue v, 33
    luaH_set L, t, k, v
    CheckL "table: float 3.0 key", ivalue(luaH_getint(t, 3)), 33

    ' A non-integral float goes to the hash part.
    setfltvalue k, 3.5
    setivalue v, 35
    luaH_set L, t, k, v
    CheckL "table: float 3.5 key", ivalue(luaH_get(t, k)), 35

    luaH_free L, t
    MemFree stk
    MemFree sp
    MemFree v
    MemFree k
    MemFree lg
End Sub

' ltm.h maskflags = 0x3F; kept as a function because mTable's constant is
' Private and the self-test lives in another module.
Private Function MASKFLAGSTest() As Long
    MASKFLAGSTest = 63
End Function

'--- mTM (ltm.c) ----------------------------------------------------------------
' Metamethod used by TestTM: returns the integer 555.
Public Function SelfTestMMAdd(ByVal L As Long) As Long
    Dim top As Long
    top = MemGetLong(L + LS_TOP)
    setivalue top, 555
    MemPutLong L + LS_TOP, top + SV_SIZE
    SelfTestMMAdd = 1
End Function

Private Sub TestTM()
    Dim lg As Long
    Dim L As Long
    Dim g As Long
    Dim mt As Long
    Dim t As Long
    Dim o As Long
    Dim key As Long
    Dim val As Long
    Dim tm As Long
    Dim s As Long
    Dim p As Long
    Dim ta As Long
    Dim tb As Long
    Dim stk As Long
    Dim p1 As Long
    Dim p2 As Long
    Dim res As Long

    L = lua_newstate(FnPtr(AddressOf SelfTestAlloc), 0)
    If L = 0 Then
        Check "tm: state", False, ""
        Exit Sub
    End If
    g = G_(L)
    TableInit
    ' luaS_init/luaT_init already ran in f_luaopen

    Check "tm: __add name", _
          (CStringA(getstr(MemGetLong(g + GS_TMNAME + TM_ADD * 4))) = "__add"), _
          CStringA(getstr(MemGetLong(g + GS_TMNAME + TM_ADD * 4)))
    Check "tm: __close name", _
          (CStringA(getstr(MemGetLong(g + GS_TMNAME + TM_CLOSE * 4))) = "__close"), ""
    Check "tm: typename none", (CStringA(ttypename(LUA_TNONE)) = "no value"), CStringA(ttypename(LUA_TNONE))
    Check "tm: typename nil", (CStringA(ttypename(LUA_TNIL)) = "nil"), ""
    Check "tm: typename table", (CStringA(ttypename(LUA_TTABLE)) = "table"), ""
    Check "tm: typename out of range", (ttypename(LUA_TOTALTYPES) = 0), ""

    mt = luaH_new(L)
    t = luaH_new(L)
    key = MemAllocZero(TV_SIZE)
    val = MemAllocZero(TV_SIZE)
    o = MemAllocZero(TV_SIZE)

    p = AllocCStringA("__len")
    s = luaS_newlstr(L, p, 5)
    MemFree p
    setsvalue L, key, s
    setivalue val, 5
    luaH_set L, mt, key, val
    MemPutLong t + TB_METATABLE, mt
    sethvalue L, o, t

    tm = luaT_gettmbyobj(L, o, TM_LEN)
    CheckL "tm: gettmbyobj __len", ivalue(tm), 5

    tm = luaT_gettm(mt, TM_LEN, s)
    CheckL "tm: gettm __len", ivalue(tm), 5

    tm = luaT_gettm(mt, TM_ADD, MemGetLong(g + GS_TMNAME + TM_ADD * 4))
    Check "tm: gettm missing", (tm = 0), ""
    Check "tm: flags cached", _
          ((MemGetByte(mt + TB_FLAGS) And U32Shl(1, TM_ADD)) <> 0), ""

    Check "tm: objtypename table", (CStringA(luaT_objtypename(L, o)) = "table"), _
          CStringA(luaT_objtypename(L, o))

    p = AllocCStringA("__name")
    s = luaS_newlstr(L, p, 6)
    MemFree p
    setsvalue L, key, s
    p = AllocCStringA("widget")
    s = luaS_newlstr(L, p, 6)
    MemFree p
    setsvalue L, val, s
    luaH_set L, mt, key, val
    Check "tm: objtypename __name", (CStringA(luaT_objtypename(L, o)) = "widget"), _
          CStringA(luaT_objtypename(L, o))

    setivalue o, 3
    Check "tm: no metatable gives nil", ttisnil(luaT_gettmbyobj(L, o, TM_ADD)), ""

    ' __add metamethod: luaT_trybinTM must call the C function through mDo.
    p = AllocCStringA("__add")
    s = luaS_newlstr(L, p, 5)
    MemFree p
    setsvalue L, key, s
    setfvalue val, FnPtr(AddressOf SelfTestMMAdd)
    luaH_set L, mt, key, val

    ta = luaH_new(L)
    tb = luaH_new(L)
    MemPutLong ta + TB_METATABLE, mt
    MemPutLong tb + TB_METATABLE, mt
    stk = MemGetLong(L + LS_STACK)
    p1 = stk + SV_SIZE
    p2 = stk + 2 * SV_SIZE
    res = stk + 3 * SV_SIZE
    sethvalue L, p1, ta
    sethvalue L, p2, tb
    MemPutLong L + LS_TOP, stk + 4 * SV_SIZE

    tm = luaT_gettmbyobj(L, p1, TM_ADD)
    Check "tm: __add lookup", Not ttisnil(tm), ""
    If Not ttisnil(tm) Then
        CheckL "tm: __add tag", ttypetag(tm), LUA_VLCF
        luaT_trybinTM L, p1, p2, res, TM_ADD
        CheckL "tm: __add metamethod result", ivalue(res), 555
    End If

    MemFree o
    MemFree val
    MemFree key
    lua_close L
End Sub

'--- mState (lstate.c) ----------------------------------------------------------
Private Sub TestState()
    Dim L As Long
    Dim L1 As Long
    Dim g As Long
    Dim reg As Long
    Dim ci As Long
    Dim p As Long
    Dim ts As Long

    TableInit
    L = lua_newstate(FnPtr(AddressOf SelfTestAlloc), 0)
    Check "state: lua_newstate", (L <> 0), ""
    If L = 0 Then Exit Sub
    g = G_(L)

    CheckL "state: thread tag", MemGetByte(L + LS_TT), LUA_VTHREAD
    CheckL "state: currentwhite", MemGetByte(g + GS_CURRENTWHITE), Pow2(WHITE0BIT)
    Check "state: complete", completestate(g), ""
    CheckL "state: g points back", MemGetLong(L + LS_G), g
    Check "state: stack allocated", (MemGetLong(L + LS_STACK) <> 0), ""
    CheckL "state: stack_last", MemGetLong(L + LS_STACK_LAST) - MemGetLong(L + LS_STACK), BASIC_STACK_SIZE * SV_SIZE
    Check "state: ci is base_ci", (MemGetLong(L + LS_CI) = L + LS_BASE_CI), ""
    CheckL "state: nci", MemGetUShort(L + LS_NCI), 0
    CheckL "state: top is one slot in", MemGetLong(L + LS_TOP) - MemGetLong(L + LS_STACK), SV_SIZE
    Check "state: base ci function slot nil", ttisnil(MemGetLong(L + LS_STACK)), ""
    CheckL "state: base ci callstatus", MemGetUShort(L + LS_BASE_CI + CI_CALLSTATUS), CIST_C
    CheckL "state: nCcalls non-yieldable", MemGetLong(L + LS_NCCALLS) And &HFFFF0000, &H10000

    Check "state: registry set", ttisnil(g + GS_L_REGISTRY) = False, ""
    CheckL "state: registry type", ttype(g + GS_L_REGISTRY), LUA_TTABLE
    reg = hvalue(g + GS_L_REGISTRY)
    CheckL "state: registry alimit", MemGetLong(reg + TB_ALIMIT), 2
    CheckL "state: registry mainthread", thvalue(MemGetLong(reg + TB_ARRAY)), L
    CheckL "state: registry globals type", ttype(MemGetLong(reg + TB_ARRAY) + TV_SIZE), LUA_TTABLE

    Check "state: __index name", _
          (CStringA(getstr(MemGetLong(g + GS_TMNAME + TM_INDEX * 4))) = "__index"), ""
    p = AllocCStringA("while")
    ts = luaS_new(L, p)
    CheckL "state: reserved word extra", MemGetByte(ts + TS_EXTRA), 22
    CheckL "state: reserved word tag", MemGetByte(ts + TS_TT), LUA_VSHRSTR
    MemFree p
    p = AllocCStringA("_ENV")
    ts = luaS_new(L, p)
    Check "state: _ENV fixed", iswhite(ts) = False, ""
    MemFree p

    ' CallInfo allocation. luaE_extendCI requires L->ci to be the last ci in
    ' the list, so the test advances L->ci between calls as precall would.
    ci = luaE_extendCI(L)
    Check "state: extendCI", (ci <> 0), ""
    CheckL "state: nci after extend", MemGetUShort(L + LS_NCI), 1
    CheckL "state: base ci next", MemGetLong(L + LS_BASE_CI + CI_NEXT), ci
    MemPutLong L + LS_CI, ci
    ci = luaE_extendCI(L)
    CheckL "state: nci after second extend", MemGetUShort(L + LS_NCI), 2
    MemPutLong L + LS_CI, ci
    ci = luaE_extendCI(L)
    CheckL "state: nci after third extend", MemGetUShort(L + LS_NCI), 3
    MemPutLong L + LS_CI, MemGetLong(L + LS_BASE_CI + CI_NEXT)  ' ci1
    luaE_shrinkCI L
    CheckL "state: nci after shrinkCI", MemGetUShort(L + LS_NCI), 2

    CheckL "state: setcstacklimit", lua_setcstacklimit(L, 0), LUAI_MAXCCALLS
    luaE_incCstack L
    CheckL "state: getCcalls after inc", MemGetLong(L + LS_NCCALLS) And &HFFFF&, 1

    ' New thread.
    L1 = lua_newthread(L)
    Check "state: lua_newthread", (L1 <> 0), ""
    CheckL "state: thread tag", MemGetByte(L1 + LS_TT), LUA_VTHREAD
    Check "state: thread stack", (MemGetLong(L1 + LS_STACK) <> 0), ""
    CheckL "state: thread shares g", MemGetLong(L1 + LS_G), g
    CheckL "state: thread anchored", thvalue(MemGetLong(L + LS_TOP) - SV_SIZE), L1
    ' Leave L1 anchored: lua_close collects it through freeobj/luaE_freethread.
    ' (Freeing a thread that is still in 'allgc' would leave a dangling entry.)

    lua_close L
    Check "state: closed", True, ""
End Sub

'--- mDo (ldo.c) ----------------------------------------------------------------
' C function used by TestDo: pushes one integer result (123).
Public Function SelfTestCFunc(ByVal L As Long) As Long
    Dim top As Long
    top = MemGetLong(L + LS_TOP)
    setivalue top, 123
    MemPutLong L + LS_TOP, top + SV_SIZE
    SelfTestCFunc = 1
End Function

' Protected-call body: pushes an error object and throws.
Public Sub SelfTestThrower(ByVal L As Long, ByVal ud As Long)
    Dim top As Long
    top = MemGetLong(L + LS_TOP)
    setivalue top, 77
    MemPutLong L + LS_TOP, top + SV_SIZE
    luaD_throw L, LUA_ERRRUN
End Sub

Private Sub TestDo()
    Dim L As Long
    Dim L1 As Long
    Dim stk As Long
    Dim func As Long
    Dim size As Long
    Dim oldtop As Long
    Dim status As Long

    L = lua_newstate(FnPtr(AddressOf SelfTestAlloc), 0)
    Check "do: state", (L <> 0), ""
    If L = 0 Then Exit Sub
    stk = MemGetLong(L + LS_STACK)

    '--- stack growth / shrink ------------------------------------------------
    size = (MemGetLong(L + LS_STACK_LAST) - stk) \ SV_SIZE
    CheckL "do: initial stack size", size, BASIC_STACK_SIZE
    Check "do: growstack", luaD_growstack(L, 10, 1), ""
    CheckL "do: stack doubled", (MemGetLong(L + LS_STACK_LAST) - MemGetLong(L + LS_STACK)) \ SV_SIZE, size * 2
    Call luaD_shrinkstack(L)
    Check "do: shrinkstack reduces", _
          ((MemGetLong(L + LS_STACK_LAST) - MemGetLong(L + LS_STACK)) \ SV_SIZE) < size * 2, ""

    '--- calling a C (VB) function -------------------------------------------
    stk = MemGetLong(L + LS_STACK)
    func = stk + SV_SIZE
    setfvalue func, FnPtr(AddressOf SelfTestCFunc)
    setivalue func + SV_SIZE, 5
    MemPutLong L + LS_TOP, func + 2 * SV_SIZE
    Call luaD_call(L, func, 1)
    CheckL "do: C call result", ivalue(func), 123
    CheckL "do: top after C call", MemGetLong(L + LS_TOP), func + SV_SIZE
    CheckL "do: ci restored", MemGetLong(L + LS_CI), L + LS_BASE_CI

    '--- protected call -------------------------------------------------------
    MemPutLong L + LS_TOP, func
    oldtop = func - MemGetLong(L + LS_STACK)
    status = luaD_pcall(L, FnPtr(AddressOf SelfTestThrower), 0, oldtop, 0)
    CheckL "do: pcall status", status, LUA_ERRRUN
    CheckL "do: error object at oldtop", ivalue(MemGetLong(L + LS_STACK) + oldtop), 77
    CheckL "do: top after pcall", MemGetLong(L + LS_TOP), MemGetLong(L + LS_STACK) + oldtop + SV_SIZE

    '--- rawrunprotected ------------------------------------------------------
    MemPutLong L + LS_TOP, func
    status = luaD_rawrunprotected(L, FnPtr(AddressOf SelfTestThrower), 0)
    CheckL "do: rawrunprotected status", status, LUA_ERRRUN

    '--- inctop ---------------------------------------------------------------
    MemPutLong L + LS_TOP, func
    Call luaD_inctop(L)
    CheckL "do: inctop", MemGetLong(L + LS_TOP), func + SV_SIZE

    '--- yieldability ---------------------------------------------------------
    CheckL "do: main thread not yieldable", lua_isyieldable(L), 0
    L1 = lua_newthread(L)
    CheckL "do: new thread yieldable", lua_isyieldable(L1), 1
    ' Leave L1 anchored; lua_close collects it through luaE_freethread.

    lua_close L
End Sub
'--- mObjectLib: tostring / pushfstring -----------------------------------------
Public Sub SelfTestRaiseError(ByVal L As Long, ByVal ud As Long)
    luaG_runerror L, "boom"
End Sub

Private Sub TestPushFmt()
    Dim L As Long
    Dim obj As Long
    Dim p As Long
    Dim q As Long
    Dim ts As Long
    Dim stk As Long
    Dim status As Long

    L = lua_newstate(FnPtr(AddressOf SelfTestAlloc), 0)
    Check "fmt: state", (L <> 0), ""
    If L = 0 Then Exit Sub
    stk = MemGetLong(L + LS_STACK)
    obj = MemAllocZero(TV_SIZE)

    '--- luaO_tostring --------------------------------------------------------
    setivalue obj, 42
    luaO_tostring L, obj
    Check "fmt: integer tostring tag", ttisstring(obj), ""
    Check "fmt: integer tostring text", (CStringA(getstr(tsvalue(obj))) = "42"), CStringA(getstr(tsvalue(obj)))

    setfltvalue obj, 2.5
    luaO_tostring L, obj
    Check "fmt: float tostring text", (CStringA(getstr(tsvalue(obj))) = "2.5"), CStringA(getstr(tsvalue(obj)))

    setfltvalue obj, 2#
    luaO_tostring L, obj
    Check "fmt: integral float gets .0", (CStringA(getstr(tsvalue(obj))) = "2.0"), CStringA(getstr(tsvalue(obj)))

    '--- luaO_pushfstring -----------------------------------------------------
    MemPutLong L + LS_TOP, stk + SV_SIZE
    p = luaO_pushfstring(L, "plain")
    Check "fmt: plain", (CStringA(p) = "plain"), CStringA(p)

    MemPutLong L + LS_TOP, stk + SV_SIZE
    p = luaO_pushfstring1(L, "%d", 7)
    Check "fmt: %d", (CStringA(p) = "7"), CStringA(p)

    MemPutLong L + LS_TOP, stk + SV_SIZE
    q = AllocCStringA("hi")
    p = luaO_pushfstring1(L, "%s", q)
    Check "fmt: %s pointer", (CStringA(p) = "hi"), CStringA(p)
    MemFree q

    MemPutLong L + LS_TOP, stk + SV_SIZE
    p = luaO_pushfstring1(L, "%s", "hi")
    Check "fmt: %s", (CStringA(p) = "hi"), CStringA(p)

    MemPutLong L + LS_TOP, stk + SV_SIZE
    p = luaO_pushfstring2(L, "%s: %p", "table", &H12345678&)
    Check "fmt: %p", (InStr(1, CStringA(p), "12345678") > 0), CStringA(p)

    MemPutLong L + LS_TOP, stk + SV_SIZE
    p = luaO_pushfstring1(L, "%f", 2.5)
    Check "fmt: %f", (CStringA(p) = "2.5"), CStringA(p)

    MemPutLong L + LS_TOP, stk + SV_SIZE
    p = luaO_pushfstring2(L, "%d%s", 7, "hi")
    Check "fmt: %d%s", (CStringA(p) = "7hi"), CStringA(p)

    MemPutLong L + LS_TOP, stk + SV_SIZE
    p = luaO_pushfstring3(L, "x=%d y=%s z=%f", 7, "hi", 2.5)
    Check "fmt: pushfstring text", (CStringA(p) = "x=7 y=hi z=2.5"), CStringA(p)
    CheckL "fmt: pushfstring top", MemGetLong(L + LS_TOP), stk + 2 * SV_SIZE
    ts = tsvalue(MemGetLong(L + LS_TOP) - SV_SIZE)
    Check "fmt: pushed Lua string", (CStringA(getstr(ts)) = "x=7 y=hi z=2.5"), ""

    MemPutLong L + LS_TOP, stk + SV_SIZE
    p = luaO_pushfstring2(L, "%c%c", 65, 66)
    Check "fmt: %c", (CStringA(p) = "AB"), CStringA(p)

    MemPutLong L + LS_TOP, stk + SV_SIZE
    p = luaO_pushfstring(L, "100%%")
    Check "fmt: %%", (CStringA(p) = "100%"), CStringA(p)

    MemPutLong L + LS_TOP, stk + SV_SIZE
    p = luaO_pushfstring1(L, "%s", 0)
    Check "fmt: null string", (CStringA(p) = "(null)"), CStringA(p)

    ' %U emits UTF-8 bytes (not a VB6 Unicode conversion)
    MemPutLong L + LS_TOP, stk + SV_SIZE
    p = luaO_pushfstring1(L, "%U", &H20AC&)
    ts = tsvalue(MemGetLong(L + LS_TOP) - SV_SIZE)
    CheckL "fmt: %U length", tsslen(ts), 3
    CheckL "fmt: %U byte 0", MemGetByte(getstr(ts)), &HE2
    CheckL "fmt: %U byte 1", MemGetByte(getstr(ts) + 1), &H82
    CheckL "fmt: %U byte 2", MemGetByte(getstr(ts) + 2), &HAC

    '--- luaG_runerror produces a Lua string error object ---------------------
    MemPutLong L + LS_TOP, stk + SV_SIZE
    status = luaD_rawrunprotected(L, FnPtr(AddressOf SelfTestRaiseError), 0)
    CheckL "fmt: runerror status", status, LUA_ERRRUN
    ts = tsvalue(MemGetLong(L + LS_TOP) - SV_SIZE)
    Check "fmt: runerror message", (CStringA(getstr(ts)) = "boom"), CStringA(getstr(ts))

    MemFree obj
    lua_close L
End Sub

'--- mVM helpers (lvm.c) --------------------------------------------------------
Public Function SelfTestIndexFunc(ByVal L As Long) As Long
    Dim top As Long
    m_mmCalls = m_mmCalls + 1
    top = MemGetLong(L + LS_TOP)
    setivalue top, 777
    MemPutLong L + LS_TOP, top + SV_SIZE
    SelfTestIndexFunc = 1
End Function

Private Sub TestVM()
    Dim L As Long
    Dim stk As Long
    Dim a As Long
    Dim b As Long
    Dim c As Long
    Dim ra As Long
    Dim key As Long
    Dim val As Long
    Dim h As Long
    Dim mt As Long
    Dim slot As Long
    Dim p As Long
    Dim ts1 As Long
    Dim ts2 As Long
    Dim tsx As Long
    Dim tsv As Long

    L = lua_newstate(FnPtr(AddressOf SelfTestAlloc), 0)
    Check "vm: state", (L <> 0), ""
    If L = 0 Then Exit Sub
    stk = MemGetLong(L + LS_STACK)

    a = MemAllocZero(TV_SIZE)
    b = MemAllocZero(TV_SIZE)
    c = MemAllocZero(TV_SIZE)
    ra = MemAllocZero(TV_SIZE)
    key = MemAllocZero(TV_SIZE)
    val = MemAllocZero(TV_SIZE)

    '--- equality / comparisons ----------------------------------------------
    setivalue a, 10
    setivalue b, 10
    Check "vm: integer equality", luaV_equalobj(L, a, b), ""
    setfltvalue b, 10#
    Check "vm: int/float equality", luaV_equalobj(L, a, b), ""
    setivalue b, 11
    Check "vm: inequality", Not luaV_equalobj(L, a, b), ""

    setivalue a, 10
    setivalue b, 3
    Check "vm: 3 < 10", luaV_lessthan(L, b, a), ""
    Check "vm: not 10 < 3", Not luaV_lessthan(L, a, b), ""
    setfltvalue b, 10.5
    Check "vm: 10 < 10.5", luaV_lessthan(L, a, b), ""
    Check "vm: 10 <= 10.0", luaV_lessequal(L, a, a), ""

    p = AllocCStringA("abc")
    ts1 = luaS_newlstr(L, p, 3)
    MemFree p
    p = AllocCStringA("abd")
    ts2 = luaS_newlstr(L, p, 3)
    MemFree p
    setsvalue L, a, ts1
    setsvalue L, b, ts2
    Check "vm: string less", luaV_lessthan(L, a, b), ""
    Check "vm: string not equal", Not luaV_equalobj(L, a, b), ""

    '--- length --------------------------------------------------------------
    h = luaH_new(L)
    setivalue c, 1
    luaH_setint L, h, 1, c
    setivalue c, 2
    luaH_setint L, h, 2, c
    setivalue c, 3
    luaH_setint L, h, 3, c
    sethvalue L, a, h
    luaV_objlen L, ra, a
    CheckL "vm: table length", ivalue(ra), 3

    setsvalue L, a, ts1
    luaV_objlen L, ra, a
    CheckL "vm: string length", ivalue(ra), 3

    '--- concatenation -------------------------------------------------------
    p = AllocCStringA("def")
    tsx = luaS_newlstr(L, p, 3)
    MemFree p
    MemPutLong L + LS_TOP, stk + SV_SIZE
    setsvalue L, stk + SV_SIZE, ts1
    setivalue stk + 2 * SV_SIZE, 123
    setsvalue L, stk + 3 * SV_SIZE, tsx
    MemPutLong L + LS_TOP, stk + 4 * SV_SIZE
    luaV_concat L, 3
    tsv = tsvalue(MemGetLong(L + LS_TOP) - SV_SIZE)
    Check "vm: concat text", (CStringA(getstr(tsv)) = "abc123def"), CStringA(getstr(tsv))

    '--- __index through a metamethod ---------------------------------------
    mt = luaH_new(L)
    p = AllocCStringA("__index")
    tsv = luaS_newlstr(L, p, 7)
    MemFree p
    setsvalue L, key, tsv
    setfvalue val, FnPtr(AddressOf SelfTestIndexFunc)
    luaH_set L, mt, key, val
    invalidateTMcache mt
    MemPutLong h + TB_METATABLE, mt

    CheckL "vm: h metatable", MemGetLong(h + TB_METATABLE), mt
    slot = luaH_get(mt, key)
    Check "vm: mt has __index", Not ttisnil(slot), ""
    If Not ttisnil(slot) Then CheckL "vm: __index tag", ttypetag(slot), LUA_VLCF
    Check "vm: fasttm __index", Not ttisnil(fasttm(L, mt, TM_INDEX)), ""

    p = AllocCStringA("missing")
    tsv = luaS_newlstr(L, p, 7)
    MemFree p
    setsvalue L, key, tsv
    setsvalue L, a, h
    slot = luaH_get(h, key)
    MemPutLong L + LS_TOP, stk + SV_SIZE
    m_mmCalls = 0
    luaV_finishget L, a, key, stk + SV_SIZE, slot
    CheckL "vm: __index called", m_mmCalls, 1
    CheckL "vm: __index raw", ivalue(stk + 4 * SV_SIZE), 777
    CheckL "vm: __index result", ivalue(stk + SV_SIZE), 777

    '--- plain table set through luaV_finishset ------------------------------
    p = AllocCStringA("fresh")
    tsv = luaS_newlstr(L, p, 5)
    MemFree p
    setsvalue L, key, tsv
    setivalue val, 55
    slot = luaH_get(h, key)
    luaV_finishset L, a, key, val, slot
    tsv = luaH_get(h, key)
    CheckL "vm: finishset value", ivalue(tsv), 55

    MemFree val
    MemFree key
    MemFree ra
    MemFree c
    MemFree b
    MemFree a
    lua_close L
End Sub

'--- mApi (lapi.c) --------------------------------------------------------------
Public Function SelfTestApiAdd(ByVal L As Long) As Long
    Dim ci As Long
    Dim f As Long
    Dim top As Long
    ci = MemGetLong(L + LS_CI)
    f = MemGetLong(ci + CI_FUNC)
    top = MemGetLong(L + LS_TOP)
    setivalue top, ivalue(f + SV_SIZE) + ivalue(f + 2 * SV_SIZE)
    MemPutLong L + LS_TOP, top + SV_SIZE
    SelfTestApiAdd = 1
End Function

Public Function SelfTestApiFail(ByVal L As Long) As Long
    luaG_runerror L, "api boom"
    SelfTestApiFail = 0
End Function

Private Sub TestApi()
    Dim L As Long
    Dim p As Long
    Dim status As Long
    Dim count As Long
    Dim top As Long

    L = lua_newstate(FnPtr(AddressOf SelfTestAlloc), 0)
    Check "api: state", (L <> 0), ""
    If L = 0 Then Exit Sub

    '--- stack / numbers ------------------------------------------------------
    lua_pushinteger L, 10
    lua_pushinteger L, 20
    CheckL "api: gettop", lua_gettop(L), 2
    CheckL "api: tointeger -1", lua_tointegerx(L, -1, 0), 20
    CheckL "api: type -1", lua_type(L, -1), LUA_TNUMBER
    Check "api: isinteger", lua_isinteger(L, -2), ""
    CheckL "api: compare LT", lua_compare(L, -2, -1, LUA_OPLT), 1
    CheckL "api: compare LE false", lua_compare(L, -1, -2, LUA_OPLE), 0

    lua_arith L, LUA_OPADD
    CheckL "api: arith add", lua_tointegerx(L, -1, 0), 30
    CheckL "api: gettop after arith", lua_gettop(L), 1

    lua_pushnumber L, 2.5
    Check "api: isnumber", lua_isnumber(L, -1), ""
    CheckD "api: tonumber", lua_tonumberx(L, -1, 0), 2.5

    p = AllocCStringA("hello")
    lua_pushstring L, p
    MemFree p
    Check "api: isstring", lua_isstring(L, -1), ""
    Check "api: tolstring", (CStringA(lua_tolstring(L, -1, 0)) = "hello"), ""

    lua_pushboolean L, 1
    CheckL "api: toboolean", lua_toboolean(L, -1), 1
    lua_pushnil L
    CheckL "api: type nil", lua_type(L, -1), LUA_TNIL
    CheckL "api: toboolean nil", lua_toboolean(L, -1), 0

    '--- tables ---------------------------------------------------------------
    lua_settop L, 0
    lua_createtable L, 0, 2
    p = AllocCStringA("x")
    lua_pushstring L, p
    lua_pushinteger L, 5
    lua_settable L, 1
    p = AllocCStringA("x")
    CheckL "api: getfield x", lua_getfield(L, 1, p), LUA_TNUMBER
    CheckL "api: getfield value", lua_tointegerx(L, -1, 0), 5
    MemFree p

    lua_settop L, 0
    lua_createtable L, 4, 0
    p = AllocCStringA("x")
    lua_pushinteger L, 7
    lua_setfield L, 1, p
    lua_getfield L, 1, p
    CheckL "api: setfield/getfield", lua_tointegerx(L, -1, 0), 7
    MemFree p

    lua_settop L, 0
    lua_createtable L, 4, 0
    lua_pushinteger L, 1
    lua_rawseti L, 1, 1
    lua_pushinteger L, 2
    lua_rawseti L, 1, 2
    lua_pushinteger L, 3
    lua_rawseti L, 1, 3
    lua_rawgeti L, 1, 3
    CheckL "api: rawgeti", lua_tointegerx(L, -1, 0), 3
    lua_len L, 1
    CheckL "api: lua_len", lua_tointegerx(L, -1, 0), 3

    '--- iteration ------------------------------------------------------------
    lua_settop L, 0
    lua_createtable L, 0, 2
    p = AllocCStringA("a")
    lua_pushstring L, p
    lua_pushinteger L, 1
    lua_settable L, 1
    p = AllocCStringA("b")
    lua_pushstring L, p
    lua_pushinteger L, 2
    lua_settable L, 1
    MemFree p

    lua_pushnil L
    count = 0
    Do While lua_next(L, 1) <> 0
        count = count + 1
        lua_settop L, -2
    Loop
    CheckL "api: next count", count, 2

    '--- concatenation --------------------------------------------------------
    lua_settop L, 0
    p = AllocCStringA("a")
    lua_pushstring L, p
    lua_pushstring L, p
    lua_pushstring L, p
    MemFree p
    lua_concat L, 3
    Check "api: concat", (CStringA(lua_tolstring(L, -1, 0)) = "aaa"), ""

    '--- calls ----------------------------------------------------------------
    lua_settop L, 0
    lua_pushcclosure L, FnPtr(AddressOf SelfTestApiAdd), 0
    lua_pushinteger L, 3
    lua_pushinteger L, 4
    lua_callk L, 2, 1, 0, 0
    CheckL "api: call result", lua_tointegerx(L, -1, 0), 7
    CheckL "api: call top", lua_gettop(L), 1

    lua_settop L, 0
    lua_pushcclosure L, FnPtr(AddressOf SelfTestApiFail), 0
    status = lua_pcallk(L, 0, 0, 0, 0, 0)
    CheckL "api: pcall status", status, LUA_ERRRUN
    Check "api: pcall message", (CStringA(lua_tolstring(L, -1, 0)) = "api boom"), ""

    '--- VB closure (light VB function) --------------------------------------
    lua_settop L, 0
    lua_pushvbclosure L, FnPtr(AddressOf SelfTestApiAdd), 0
    CheckL "api: pushvbclosure type", lua_type(L, -1), LUA_TFUNCTION
    lua_pushinteger L, 5
    lua_pushinteger L, 6
    lua_callk L, 2, 1, 0, 0
    CheckL "api: pushvbclosure call", lua_tointegerx(L, -1, 0), 11

    lua_settop L, 0
    lua_pushinteger L, 9
    lua_pushvbclosure L, FnPtr(AddressOf SelfTestApiAdd), 1
    CheckL "api: pushvbclosure n>0 no-op", lua_gettop(L), 1
    CheckL "api: pushvbclosure n>0 value", lua_tointegerx(L, 1, 0), 9

    '--- rotate / copy / pushvalue --------------------------------------------
    lua_settop L, 0
    lua_pushinteger L, 1
    lua_pushinteger L, 2
    lua_pushinteger L, 3
    lua_rotate L, 1, 1
    CheckL "api: rotate first", lua_tointegerx(L, 1, 0), 3
    lua_copy L, 1, 3
    CheckL "api: copy", lua_tointegerx(L, 3, 0), 3
    lua_pushvalue L, 2
    CheckL "api: pushvalue", lua_tointegerx(L, -1, 0), 1

    '--- globals --------------------------------------------------------------
    lua_settop L, 0
    p = AllocCStringA("gtest")
    lua_pushinteger L, 77
    lua_setglobal L, p
    CheckL "api: getglobal tag", lua_getglobal(L, p), LUA_TNUMBER
    CheckL "api: getglobal value", lua_tointegerx(L, -1, 0), 77
    MemFree p

    '--- light userdata / rawgetp / rawsetp --------------------------------
    lua_settop L, 0
    lua_createtable L, 0, 2
    lua_pushinteger L, 88
    lua_rawsetp L, 1, &H1234&
    CheckL "api: rawgetp tag", lua_rawgetp(L, 1, &H1234&), LUA_TNUMBER
    CheckL "api: rawgetp value", lua_tointegerx(L, -1, 0), 88

    '--- userdata -------------------------------------------------------------
    lua_settop L, 0
    Dim umem As Long
    umem = lua_newuserdatauv(L, 8, 2)
    Check "api: userdata mem", (umem <> 0), ""
    CheckL "api: userdata type", lua_type(L, -1), LUA_TUSERDATA
    CheckL "api: userdata len", lua_rawlen(L, -1), 8
    lua_pushinteger L, 99
    CheckL "api: setiuservalue", lua_setiuservalue(L, -2, 1), 1
    CheckL "api: getiuservalue tag", lua_getiuservalue(L, -1, 1), LUA_TNUMBER
    CheckL "api: getiuservalue value", lua_tointegerx(L, -1, 0), 99
    CheckL "api: getiuservalue none", lua_getiuservalue(L, -2, 5), LUA_TNONE
    Check "api: touserdata", (lua_touserdata(L, 1) = umem), ""

    '--- upvalues -------------------------------------------------------------
    lua_settop L, 0
    lua_pushinteger L, 42
    lua_pushcclosure L, FnPtr(AddressOf SelfTestApiAdd), 1
    Check "api: getupvalue C", (lua_getupvalue(L, -1, 1) <> 0), ""
    CheckL "api: getupvalue C value", lua_tointegerx(L, -1, 0), 42
    lua_settop L, 1
    lua_pushinteger L, 100
    Check "api: setupvalue C", (lua_setupvalue(L, -2, 1) <> 0), ""
    Check "api: getupvalue C again", (lua_getupvalue(L, -1, 1) <> 0), ""
    CheckL "api: getupvalue C new", lua_tointegerx(L, -1, 0), 100
    Check "api: upvalueid C", (lua_upvalueid(L, 1, 1) <> 0), ""

    '--- threads / pointers --------------------------------------------------
    lua_settop L, 0
    Dim newth As Long
    Dim L2 As Long
    newth = lua_newthread(L)
    Check "api: newthread", (newth <> 0), ""
    L2 = lua_tothread(L, -1)
    Check "api: tothread", (L2 = newth), ""
    Check "api: topointer thread", (lua_topointer(L, -1) = newth), ""
    lua_pushinteger L, 5
    lua_pushinteger L, 6
    lua_xmove L, L2, 2
    CheckL "api: xmove target top", lua_gettop(L2), 2
    CheckL "api: xmove source top", lua_gettop(L), 1

    '--- allocator / watermark ------------------------------------------------
    Check "api: getallocf", (lua_getallocf(L, 0) <> 0), ""
    CheckL "api: watermark first byte", MemGetByte(lua_watermark()), &H42

    lua_close L
End Sub

Private Sub TestLex()
    Dim L As Long
    Dim ls As Long
    Dim z As Long
    Dim mb As Long
    Dim src As Long
    Dim ts As Long
    Dim code As String

    L = lua_newstate(FnPtr(AddressOf SelfTestAlloc), 0)
    Check "lex: state", (L <> 0), ""
    If L = 0 Then Exit Sub

    ls = MemAllocZero(LEX_SIZE)
    z = MemAllocZero(Z_SIZE)
    mb = MemAllocZero(MB_SIZE)
    MemPutLong ls + LEX_BUFF, mb
    MemPutLong ls + LEX_H, luaH_new(L)           ' scanner string table
    ' Anchor the scanner table (luaY_parser does the same on the Lua stack).
    sethvalue L, MemGetLong(L + LS_TOP), MemGetLong(ls + LEX_H)
    MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) + SV_SIZE
    luaZ_initbuffer L, mb
    luaZ_init L, z, FnPtr(AddressOf SelfTestReader), 0

    code = "local x=42 -- c" & Chr$(10) & _
           "return 'hi' ""a\65b"" 0x1F .. [[long]]"
    m_zioSrc = AllocCStringA(code)
    m_zioLen = Len(code)
    m_zioPos = 0
    src = luaS_newliteral(L, "=lex")
    ' Anchor the chunk source (luaY_parser keeps it in the Proto).
    setsvalue L, MemGetLong(L + LS_TOP), src
    MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) + SV_SIZE

    luaX_setinput L, ls, z, src, zgetc(z)

    luaX_next ls
    CheckL "lex: local", MemGetLong(ls + LEX_T), TK_LOCAL
    luaX_next ls
    CheckL "lex: name", MemGetLong(ls + LEX_T), TK_NAME
    ts = MemGetLong(ls + LEX_T + 8)
    Check "lex: name text", (CStringA(getstr(ts)) = "x"), ""
    luaX_next ls
    CheckL "lex: assign", MemGetLong(ls + LEX_T), Asc("=")
    luaX_next ls
    CheckL "lex: integer", MemGetLong(ls + LEX_T), TK_INT
    CheckL "lex: integer value", MemGetLong(ls + LEX_T + 8), 42
    luaX_next ls
    CheckL "lex: return", MemGetLong(ls + LEX_T), TK_RETURN
    luaX_next ls
    CheckL "lex: string tag", MemGetLong(ls + LEX_T), TK_STRING
    ts = MemGetLong(ls + LEX_T + 8)
    Check "lex: string text", (CStringA(getstr(ts)) = "hi"), ""
    luaX_next ls
    CheckL "lex: escaped tag", MemGetLong(ls + LEX_T), TK_STRING
    ts = MemGetLong(ls + LEX_T + 8)
    Check "lex: escaped text", (CStringA(getstr(ts)) = "aAb"), ""
    luaX_next ls
    CheckL "lex: hex integer", MemGetLong(ls + LEX_T), TK_INT
    CheckL "lex: hex value", MemGetLong(ls + LEX_T + 8), 31
    luaX_next ls
    CheckL "lex: concat", MemGetLong(ls + LEX_T), TK_CONCAT
    luaX_next ls
    CheckL "lex: long string tag", MemGetLong(ls + LEX_T), TK_STRING
    ts = MemGetLong(ls + LEX_T + 8)
    Check "lex: long string text", (CStringA(getstr(ts)) = "long"), ""
    luaX_next ls
    CheckL "lex: eos", MemGetLong(ls + LEX_T), TK_EOS

    ' look-ahead at EOF is also EOS
    CheckL "lex: lookahead eos", luaX_lookahead(ls), TK_EOS

    MemFree m_zioSrc
    m_zioSrc = 0
    luaZ_freebuffer L, mb
    MemFree mb
    MemFree z
    MemFree ls
    lua_close L
End Sub

Private Sub TestCode()
    Dim L As Long
    Dim fs As Long
    Dim ls As Long
    Dim dyd As Long
    Dim pr As Long
    Dim h As Long
    Dim e As Long
    Dim e2 As Long
    Dim tv As Long
    Dim code As Long
    Dim pc As Long
    Dim j As Long
    Dim r As Long
    Dim ins As Long

    L = lua_newstate(FnPtr(AddressOf SelfTestAlloc), 0)
    Check "code: state", (L <> 0), ""
    If L = 0 Then Exit Sub

    fs = MemAllocZero(FS_SIZE)
    ls = MemAllocZero(LEX_SIZE)
    dyd = MemAllocZero(DD_SIZE)
    pr = luaF_newproto(L)
    h = luaH_new(L)
    e = MemAllocZero(EXP_SIZE)
    e2 = MemAllocZero(EXP_SIZE)
    tv = MemAllocZero(TV_SIZE)

    MemPutLong fs + FS_F, pr
    MemPutLong fs + FS_LS, ls
    MemPutLong fs + FS_LASTTARGET, -1
    MemPutLong ls + LEX_L, L
    MemPutLong ls + LEX_H, h
    MemPutLong ls + LEX_DYD, dyd
    MemPutLong ls + LEX_LASTLINE, 10

    MemPutLong e + EXP_T, NO_JUMP
    MemPutLong e + EXP_F, NO_JUMP
    MemPutLong e + EXP_K, VKINT
    MemPutLong e + EXP_U_IVAL, 42

    '--- constant expression --------------------------------------------------
    Check "code: exp2const", luaK_exp2const(fs, e, tv), ""
    CheckL "code: exp2const value", ivalue(tv), 42

    '--- integer load ---------------------------------------------------------
    luaK_int fs, 0, I64FromLong(5)
    code = MemGetLong(pr + P_CODE)
    ins = MemGetLong(code)
    CheckL "code: int opcode", GET_OPCODE(ins), OP_LOADI
    CheckL "code: int A", GETARG_A(ins), 0
    CheckL "code: int value", GETARG_sBx(ins), 5

    '--- LOADNIL merging ------------------------------------------------------
    luaK_nil fs, 1, 2
    luaK_nil fs, 3, 1
    CheckL "code: nil merged pc", MemGetLong(fs + FS_PC), 2
    code = MemGetLong(pr + P_CODE)
    ins = MemGetLong(code + 4)
    CheckL "code: nil opcode", GET_OPCODE(ins), OP_LOADNIL
    CheckL "code: nil A", GETARG_A(ins), 1
    CheckL "code: nil span", GETARG_B(ins), 2

    '--- jump / patch ---------------------------------------------------------
    j = luaK_jump(fs)
    luaK_patchtohere fs, j
    code = MemGetLong(pr + P_CODE)
    ins = MemGetLong(code + j * 4)
    CheckL "code: jump opcode", GET_OPCODE(ins), OP_JMP
    CheckL "code: jump offset", GETARG_sJ(ins), 0

    '--- not / constant folding ----------------------------------------------
    MemPutLong e + EXP_K, VKINT
    MemPutLong e + EXP_U_IVAL, 0
    luaK_prefix fs, OPR_NOT, e, 10
    CheckL "code: not const", MemGetLong(e + EXP_K), VFALSE

    MemPutLong e + EXP_K, VKINT
    MemPutLong e + EXP_U_IVAL, 2
    MemPutLong e2 + EXP_K, VKINT
    MemPutLong e2 + EXP_U_IVAL, 3
    MemPutLong e2 + EXP_T, NO_JUMP
    MemPutLong e2 + EXP_F, NO_JUMP
    luaK_posfix fs, OPR_ADD, e, e2, 10
    CheckL "code: fold kind", MemGetLong(e + EXP_K), VKINT
    CheckL "code: fold value", MemGetLong(e + EXP_U_IVAL), 5

    '--- exp2anyreg -----------------------------------------------------------
    MemPutLong e + EXP_K, VKINT
    MemPutLong e + EXP_U_IVAL, 7
    MemPutLong e + EXP_T, NO_JUMP
    MemPutLong e + EXP_F, NO_JUMP
    r = luaK_exp2anyreg(fs, e)
    CheckL "code: exp2anyreg reg", r, 0
    CheckL "code: exp2anyreg kind", MemGetLong(e + EXP_K), VNONRELOC
    code = MemGetLong(pr + P_CODE)
    ins = MemGetLong(code + 3 * 4)
    CheckL "code: exp2anyreg op", GET_OPCODE(ins), OP_LOADI
    CheckL "code: exp2anyreg value", GETARG_sBx(ins), 7

    '--- table constructor size ----------------------------------------------
    pc = luaK_codeABCk(fs, OP_NEWTABLE, 0, 0, 0, 0)
    luaK_code fs, 0
    luaK_settablesize fs, pc, 3, 300, 5
    code = MemGetLong(pr + P_CODE)
    ins = MemGetLong(code + pc * 4)
    CheckL "code: newtable op", GET_OPCODE(ins), OP_NEWTABLE
    CheckL "code: newtable A", GETARG_A(ins), 3
    CheckL "code: newtable B", GETARG_B(ins), 4
    CheckL "code: newtable C", GETARG_C(ins), 44
    CheckL "code: newtable k", GETARG_k(ins), 1
    ins = MemGetLong(code + (pc + 1) * 4)
    CheckL "code: extraarg op", GET_OPCODE(ins), OP_EXTRAARG
    CheckL "code: extraarg value", GETARG_Ax(ins), 1

    '--- setlist --------------------------------------------------------------
    luaK_setlist fs, 4, 2, 2
    code = MemGetLong(pr + P_CODE)
    ins = MemGetLong(code + (MemGetLong(fs + FS_PC) - 1) * 4)
    CheckL "code: setlist op", GET_OPCODE(ins), OP_SETLIST
    CheckL "code: setlist A", GETARG_A(ins), 4
    CheckL "code: setlist B", GETARG_B(ins), 2
    CheckL "code: setlist C", GETARG_C(ins), 2
    CheckL "code: setlist freereg", MemGetByte(fs + FS_FREEREG), 5

    '--- return / finish ------------------------------------------------------
    luaK_ret fs, 0, 1
    MemPutByte fs + FS_NEEDCLOSE, 1
    luaK_finish fs
    code = MemGetLong(pr + P_CODE)
    ins = MemGetLong(code + (MemGetLong(fs + FS_PC) - 1) * 4)
    CheckL "code: return op", GET_OPCODE(ins), OP_RETURN
    CheckL "code: return k", GETARG_k(ins), 1

    MemFree e2
    MemFree e
    MemFree tv
    MemFree dyd
    MemFree ls
    MemFree fs
    lua_close L
End Sub

' Parse a chunk with the translated parser and return its main LClosure.
Private Function ParseTestChunk(ByVal L As Long, ByVal code As String, _
                                ByVal dyd As Long) As Long
    Dim z As Long
    Dim mb As Long
    Dim namePtr As Long
    Dim cl As Long

    z = MemAllocZero(Z_SIZE)
    mb = MemAllocZero(MB_SIZE)
    luaZ_initbuffer L, mb
    luaZ_init L, z, FnPtr(AddressOf SelfTestReader), 0

    m_zioSrc = AllocCStringA(code)
    m_zioLen = Len(code)
    m_zioPos = 0
    namePtr = AllocCStringA("=parse")
    cl = luaY_parser(L, z, mb, dyd, namePtr, zgetc(z))
    MemFree namePtr
    MemFree m_zioSrc
    m_zioSrc = 0

    luaZ_freebuffer L, mb
    MemFree mb
    MemFree z
    ParseTestChunk = cl
End Function

Private Sub TestParser()
    Dim L As Long
    Dim dyd As Long
    Dim cl As Long
    Dim f As Long
    Dim up As Long
    Dim child As Long
    Dim code As Long
    Dim n As Long

    L = lua_newstate(FnPtr(AddressOf SelfTestAlloc), 0)
    Check "parser: state", (L <> 0), ""
    If L = 0 Then Exit Sub
    dyd = MemAllocZero(DD_SIZE)

    '--- simple chunk ---------------------------------------------------------
    cl = ParseTestChunk(L, "local x = 1 + 2" & Chr$(10) & "return x", dyd)
    Check "parser: closure", (cl <> 0), ""
    If cl <> 0 Then
        f = MemGetLong(cl + LC_P)
        Check "parser: proto", (f <> 0), ""
        CheckL "parser: upvalue count", MemGetLong(f + P_SIZEUPVALUES), 1
        up = MemGetLong(f + P_UPVALUES)
        Check "parser: env name", (CStringA(getstr(MemGetLong(up + UVD_NAME))) = "_ENV"), ""
        CheckL "parser: numparams", MemGetByte(f + P_NUMPARAMS), 0
        CheckL "parser: is vararg", MemGetByte(f + P_IS_VARARG), 1
        n = MemGetLong(f + P_SIZECODE)
        Check "parser: code nonempty", (n > 0), ""
        code = MemGetLong(f + P_CODE)
        CheckL "parser: last op", GET_OPCODE(MemGetLong(code + (n - 1) * 4)), OP_RETURN
    End If

    '--- nested function ------------------------------------------------------
    cl = ParseTestChunk(L, "local function f(a) return a + 1 end return f(4)", dyd)
    Check "parser: nested closure", (cl <> 0), ""
    If cl <> 0 Then
        f = MemGetLong(cl + LC_P)
        CheckL "parser: nested proto count", MemGetLong(f + P_SIZEP), 1
        If MemGetLong(f + P_SIZEP) > 0 Then
            child = MemGetLong(MemGetLong(f + P_P))
            CheckL "parser: child params", MemGetByte(child + P_NUMPARAMS), 1
            Check "parser: child code", (MemGetLong(child + P_SIZECODE) > 0), ""
        End If
    End If

    '--- table + if + length --------------------------------------------------
    cl = ParseTestChunk(L, "local t = {1,2,x=3}" & Chr$(10) & _
        "if t.x then t[1] = t.x + 4 end" & Chr$(10) & "return #t", dyd)
    Check "parser: table/if chunk", (cl <> 0), ""

    '--- numeric for ----------------------------------------------------------
    cl = ParseTestChunk(L, "local s=0" & Chr$(10) & _
        "for i=1,3 do s=s+i end" & Chr$(10) & "return s", dyd)
    Check "parser: for chunk", (cl <> 0), ""

    '--- generic for ----------------------------------------------------------
    cl = ParseTestChunk(L, "local s=0" & Chr$(10) & _
        "for k,v in pairs({1,2}) do s=s+v end" & Chr$(10) & "return s", dyd)
    Check "parser: generic for chunk", (cl <> 0), ""

    '--- goto / label ---------------------------------------------------------
    cl = ParseTestChunk(L, "local x=1" & Chr$(10) & _
        "goto done" & Chr$(10) & "x=x+1" & Chr$(10) & "::done:: return x", dyd)
    Check "parser: goto chunk", (cl <> 0), ""

    '--- vararg + calls -------------------------------------------------------
    cl = ParseTestChunk(L, "local function g(...) return ... end" & Chr$(10) & _
        "return g(1,2,3)", dyd)
    Check "parser: vararg chunk", (cl <> 0), ""

    '--- repeat / while -------------------------------------------------------
    cl = ParseTestChunk(L, "local n=0" & Chr$(10) & _
        "repeat n=n+1 until n==3" & Chr$(10) & _
        "while n>0 do n=n-1 end" & Chr$(10) & "return n", dyd)
    Check "parser: repeat/while chunk", (cl <> 0), ""

    MemFree MemGetLong(dyd + DD_ACTVAR_ARR)
    MemFree MemGetLong(dyd + DD_GT + LL_ARR)
    MemFree MemGetLong(dyd + DD_LABEL + LL_ARR)
    MemFree dyd
    lua_close L
End Sub

' Execute a parsed chunk and leave its nresults results on the stack.
Private Function ExecTestChunk(ByVal L As Long, ByVal code As String, ByVal dyd As Long, _
                               ByVal nresults As Long) As Boolean
    Dim cl As Long
    Dim f As Long
    cl = ParseTestChunk(L, code, dyd)
    If cl = 0 Then Exit Function
    f = MemGetLong(L + LS_TOP) - SV_SIZE
    luaD_call L, f, nresults
    ExecTestChunk = True
End Function

Private Sub TestExec()
    Dim L As Long
    Dim dyd As Long

    L = lua_newstate(FnPtr(AddressOf SelfTestAlloc), 0)
    Check "exec: state", (L <> 0), ""
    If L = 0 Then Exit Sub
    dyd = MemAllocZero(DD_SIZE)

    '--- arithmetic -----------------------------------------------------------
    Check "exec: parse add", ExecTestChunk(L, "return 1+2", dyd, 1), ""
    CheckL "exec: add", lua_tointegerx(L, -1, 0), 3
    lua_settop L, 0

    Check "exec: parse hex maxint", ExecTestChunk(L, "return 0x7FFFFFFF", dyd, 1), ""
    CheckL "exec: hex maxint", lua_tointegerx(L, -1, 0), LUA_MAXINTEGER
    lua_settop L, 0

    Check "exec: parse hex minint", ExecTestChunk(L, "return 0x80000000", dyd, 1), ""
    CheckI64 "exec: hex minint", lua_tointegerx64(L, -1, 0), I64From(&H80000000, 0)
    lua_settop L, 0

    Check "exec: parse minint local", ExecTestChunk(L, _
        "local x=0x80000000 return x", dyd, 1), ""
    CheckI64 "exec: minint local value", lua_tointegerx64(L, -1, 0), I64From(&H80000000, 0)
    lua_settop L, 0

    Check "exec: parse minint table", ExecTestChunk(L, _
        "local t={0x80000000} return t[1]", dyd, 1), ""
    CheckI64 "exec: minint table value", lua_tointegerx64(L, -1, 0), I64From(&H80000000, 0)
    lua_settop L, 0

    Check "exec: parse minint arg", ExecTestChunk(L, _
        "local f=function() end return f(0x80000000)", dyd, 1), ""
    lua_settop L, 0

    Check "exec: parse concat", ExecTestChunk(L, "return 'a'..'b'", dyd, 1), ""
    Check "exec: concat", (CStringA(lua_tolstring(L, -1, 0)) = "ab"), ""
    lua_settop L, 0

    '--- tables ---------------------------------------------------------------
    Check "exec: parse table", ExecTestChunk(L, _
        "local t={1,2,3}" & Chr$(10) & "return #t", dyd, 1), ""
    CheckL "exec: table length", lua_tointegerx(L, -1, 0), 3
    lua_settop L, 0

    Check "exec: parse field", ExecTestChunk(L, _
        "local t={x=5}" & Chr$(10) & "return t.x", dyd, 1), ""
    CheckL "exec: field value", lua_tointegerx(L, -1, 0), 5
    lua_settop L, 0

    '--- loops ----------------------------------------------------------------
    Check "exec: parse for", ExecTestChunk(L, _
        "local s=0" & Chr$(10) & "for i=1,4 do s=s+i end" & Chr$(10) & "return s", _
        dyd, 1), ""
    CheckL "exec: for sum", lua_tointegerx(L, -1, 0), 10
    lua_settop L, 0

    Check "exec: parse while", ExecTestChunk(L, _
        "local a=1" & Chr$(10) & "while a<4 do a=a+1 end" & Chr$(10) & "return a", _
        dyd, 1), ""
    CheckL "exec: while value", lua_tointegerx(L, -1, 0), 4
    lua_settop L, 0

    '--- functions ------------------------------------------------------------
    Check "exec: parse fn", ExecTestChunk(L, _
        "local function f(a) return a*2 end" & Chr$(10) & "return f(21)", dyd, 1), ""
    CheckL "exec: fn result", lua_tointegerx(L, -1, 0), 42
    lua_settop L, 0

    Check "exec: parse if", ExecTestChunk(L, _
        "if 1<2 then return 'yes' else return 'no' end", dyd, 1), ""
    Check "exec: if result", (CStringA(lua_tolstring(L, -1, 0)) = "yes"), ""
    lua_settop L, 0

    '--- multiple returns -----------------------------------------------------
    Check "exec: parse multret", ExecTestChunk(L, _
        "local function g(...) return ... end" & Chr$(10) & "return g(7,8,9)", _
        dyd, LUA_MULTRET), ""
    CheckL "exec: multret count", lua_gettop(L), 3
    CheckL "exec: multret first", lua_tointegerx(L, 1, 0), 7
    CheckL "exec: multret last", lua_tointegerx(L, 3, 0), 9
    lua_settop L, 0

    MemFree MemGetLong(dyd + DD_ACTVAR_ARR)
    MemFree MemGetLong(dyd + DD_GT + LL_ARR)
    MemFree MemGetLong(dyd + DD_LABEL + LL_ARR)
    MemFree dyd
    lua_close L
End Sub

Private Function SelfTestWriter(ByVal L As Long, ByVal p As Long, ByVal sz As Long, _
                                ByVal ud As Long) As Long
    If m_dumpLen + sz > m_dumpCap Then
        m_dumpCap = (m_dumpLen + sz + 1024) * 2
        m_dumpBuf = MemRealloc(m_dumpBuf, m_dumpCap)
    End If
    MemCopy m_dumpBuf + m_dumpLen, p, sz
    m_dumpLen = m_dumpLen + sz
    SelfTestWriter = 0
End Function

Private Sub TestLoad()
    Dim L As Long
    Dim code As String
    Dim src As Long
    Dim nm As Long
    Dim md As Long
    Dim status As Long
    Dim f As Long

    L = lua_newstate(FnPtr(AddressOf SelfTestAlloc), 0)
    Check "load: state", (L <> 0), ""
    If L = 0 Then Exit Sub

    code = "local function f(a) return a*3 end" & Chr$(10) & "return f(14)"
    src = AllocCStringA(code)
    m_zioSrc = src
    m_zioLen = Len(code)
    m_zioPos = 0

    nm = AllocCStringA("=loadtest")
    md = AllocCStringA("t")
    status = lua_load(L, FnPtr(AddressOf SelfTestReader), 0, nm, md)
    CheckL "load: text status", status, LUA_OK
    CheckL "load: text top", lua_gettop(L), 1
    MemFree md

    m_dumpLen = 0
    If m_dumpBuf = 0 Then
        m_dumpCap = 4096
        m_dumpBuf = MemAlloc(m_dumpCap)
    End If
    status = lua_dump(L, FnPtr(AddressOf SelfTestWriter), 0, 0)
    CheckL "load: dump status", status, 0
    Check "load: dump size", (m_dumpLen > 0), ""

    lua_settop L, 0
    m_zioSrc = m_dumpBuf
    m_zioLen = m_dumpLen
    m_zioPos = 0
    md = AllocCStringA("b")
    status = lua_load(L, FnPtr(AddressOf SelfTestReader), 0, nm, md)
    CheckL "load: binary status", status, LUA_OK
    MemFree md
    If status = LUA_OK Then
        f = MemGetLong(L + LS_TOP) - SV_SIZE
        luaD_call L, f, 1
        CheckL "load: dumped result", lua_tointegerx(L, -1, 0), 42
    End If

    MemFree nm
    MemFree src
    MemFree m_dumpBuf
    m_dumpBuf = 0
    m_dumpLen = 0
    m_dumpCap = 0
    lua_close L
End Sub

Private Sub TestAuxlib()
    Dim L As Long
    Dim B As Long
    Dim p As Long
    Dim ref As Long
    Dim arr(0 To 3) As Long
    Dim regs(0 To 1) As Long
    Dim status As Long
    Dim f As Long
    Dim nm As Long

    L = luaL_newstate()
    Check "aux: state", (L <> 0), ""
    If L = 0 Then Exit Sub

    '--- check functions ------------------------------------------------------
    lua_pushinteger L, 42
    CheckL "aux: checkinteger", luaL_checkinteger(L, -1), 42
    CheckD "aux: checknumber", luaL_checknumber(L, -1), 42#
    lua_pushstring L, AllocCStringA("abc")
    Check "aux: checkstring", (CStringA(luaL_checkstring(L, -1)) = "abc"), ""
    luaL_checktype L, -1, LUA_TSTRING
    luaL_checkany L, -1

    arr(0) = AllocCStringA("alpha")
    arr(1) = AllocCStringA("beta")
    arr(2) = 0
    lua_pushstring L, AllocCStringA("beta")
    CheckL "aux: checkoption", luaL_checkoption(L, -1, 0, VarPtr(arr(0))), 1
    MemFree arr(0)
    MemFree arr(1)
    lua_settop L, 0

    '--- buffer ---------------------------------------------------------------
    B = MemAllocZero(528)
    luaL_buffinit L, B
    p = AllocCStringA("ab")
    luaL_addstring B, p
    MemFree p
    p = AllocCStringA("cd")
    luaL_addlstring B, p, 2
    MemFree p
    luaL_pushresult B
    Check "aux: buffer text", (CStringA(lua_tostring(L, -1)) = "abcd"), ""
    MemFree B
    lua_settop L, 0

    '--- references -----------------------------------------------------------
    lua_newtable L
    lua_pushinteger L, 99
    ref = luaL_ref(L, 1)
    CheckL "aux: ref value", ref, 1
    lua_rawgeti L, 1, ref
    CheckL "aux: ref content", lua_tointegerx(L, -1, 0), 99
    lua_pop L, 1
    luaL_unref L, 1, ref
    lua_settop L, 0

    '--- metatables / userdata ------------------------------------------------
    nm = AllocCStringA("TEST*")
    CheckL "aux: newmetatable", luaL_newmetatable(L, nm), 1
    CheckL "aux: metatable tag", lua_type(L, -1), LUA_TTABLE
    lua_settop L, 0
    lua_getfield L, LUA_REGISTRYINDEX, nm
    CheckL "aux: metatable registered", lua_type(L, -1), LUA_TTABLE
    lua_settop L, 0
    lua_newuserdatauv L, 8, 0
    luaL_setmetatable L, nm
    Check "aux: testudata", (luaL_testudata(L, -1, nm) <> 0), ""
    MemFree nm
    lua_settop L, 0

    '--- loadstring / tolstring ----------------------------------------------
    nm = AllocCStringA("return 5")
    status = luaL_loadstring(L, nm)
    MemFree nm
    CheckL "aux: loadstring status", status, LUA_OK
    If status = LUA_OK Then
        f = MemGetLong(L + LS_TOP) - SV_SIZE
        luaD_call L, f, 1
        CheckL "aux: loadstring result", lua_tointegerx(L, -1, 0), 5
    End If
    lua_settop L, 0

    lua_pushinteger L, 7
    Check "aux: tolstring int", (CStringA(luaL_tolstring(L, -1, 0)) = "7"), ""
    lua_settop L, 0
    lua_pushnil L
    Check "aux: tolstring nil", (CStringA(luaL_tolstring(L, -1, 0)) = "nil"), ""
    lua_settop L, 0

    '--- setfuncs -------------------------------------------------------------
    lua_newtable L
    regs(0) = AllocCStringA("add")
    regs(1) = FnPtr(AddressOf SelfTestApiAdd)
    ' luaL_Reg is {name, func}; build a 2-entry array by hand
    Dim regArr(0 To 1) As Long
    Dim nameP As Long
    Dim funcP As Long
    nameP = AllocCStringA("add")
    funcP = FnPtr(AddressOf SelfTestApiAdd)
    regArr(0) = nameP
    regArr(1) = funcP
    ' append terminator using a small block
    Dim regBlk As Long
    regBlk = MemAllocZero(24)
    MemPutLong regBlk, nameP
    MemPutLong regBlk + 4, funcP
    MemPutLong regBlk + 8, 0
    MemPutLong regBlk + 12, 0
    luaL_setfuncs L, regBlk, 0
    lua_getfield L, -1, nameP
    CheckL "aux: setfuncs type", lua_type(L, -1), LUA_TFUNCTION
    lua_pushinteger L, 3
    lua_pushinteger L, 4
    lua_call L, 2, 1
    CheckL "aux: setfuncs result", lua_tointegerx(L, -1, 0), 7
    MemFree regBlk
    MemFree nameP
    MemFree regs(0)

    lua_close L
End Sub

Private Function ExecBase(ByVal L As Long, ByVal code As String, ByVal nres As Long) As Boolean
    Dim p As Long
    Dim status As Long
    p = AllocCStringA(code)
    status = luaL_loadstring(L, p)
    MemFree p
    If status <> LUA_OK Then Exit Function
    status = lua_pcallk(L, 0, nres, 0, 0, 0)
    If status <> LUA_OK Then
        TraceLine "ExecBase lua error " & CStr(status) & ": " & CStringA(lua_tostring(L, -1))
        TraceLine "  chunk: " & code
        lua_pop L, 1
        Exit Function
    End If
    ExecBase = True
End Function

Private Sub TestBase()
    Dim L As Long
    Dim status As Long

    L = luaL_newstate()
    Check "base: state", (L <> 0), ""
    If L = 0 Then Exit Sub
    luaopen_base L
    CheckL "base: globals tag", lua_type(L, -1), LUA_TTABLE
    lua_settop L, 0

    '--- type / tostring / tonumber -----------------------------------------
    Check "base: exec types", ExecBase(L, _
        "return type(1), type('x'), type(nil)", 3), ""
    Check "base: type number", (CStringA(lua_tostring(L, 1)) = "number"), ""
    Check "base: type string", (CStringA(lua_tostring(L, 2)) = "string"), ""
    Check "base: type nil", (CStringA(lua_tostring(L, 3)) = "nil"), ""
    lua_settop L, 0

    Check "base: exec tostring", ExecBase(L, _
        "return tostring(42), tostring(nil), tostring(true)", 3), ""
    Check "base: tostring int", (CStringA(lua_tostring(L, 1)) = "42"), ""
    Check "base: tostring nil", (CStringA(lua_tostring(L, 2)) = "nil"), ""
    Check "base: tostring true", (CStringA(lua_tostring(L, 3)) = "true"), ""
    lua_settop L, 0

    Check "base: exec tonumber", ExecBase(L, _
        "return tonumber('0x1F'), tonumber('z', 36), tonumber('z')", 3), ""
    CheckL "base: tonumber hex", lua_tointegerx(L, 1, 0), 31
    CheckL "base: tonumber base36", lua_tointegerx(L, 2, 0), 35
    CheckL "base: tonumber fail", lua_type(L, 3), LUA_TNIL
    lua_settop L, 0

    '--- select / rawlen -----------------------------------------------------
    Check "base: exec select", ExecBase(L, _
        "return select('#', 10, 20, 30)", 1), ""
    CheckL "base: select count", lua_tointegerx(L, -1, 0), 3
    lua_settop L, 0
    Check "base: exec select2", ExecBase(L, "return select(2, 10, 20, 30)", 2), ""
    CheckL "base: select2 first", lua_tointegerx(L, 1, 0), 20
    CheckL "base: select2 second", lua_tointegerx(L, 2, 0), 30
    lua_settop L, 0

    Check "base: exec rawlen", ExecBase(L, "return rawlen({1,2,3})", 1), ""
    CheckL "base: rawlen", lua_tointegerx(L, -1, 0), 3
    lua_settop L, 0

    '--- pcall / xpcall / error ----------------------------------------------
    Check "base: exec pcall", ExecBase(L, _
        "return pcall(function() error('boom') end)", 2), ""
    CheckL "base: pcall false", lua_toboolean(L, 1), 0
    Check "base: pcall msg", (InStr(1, CStringA(lua_tostring(L, 2)), "boom", _
        vbBinaryCompare) > 0), ""
    lua_settop L, 0

    Check "base: exec xpcall", ExecBase(L, _
        "return xpcall(function() error('bad') end, function(e) return 'X'..e end)", 2), ""
    CheckL "base: xpcall false", lua_toboolean(L, 1), 0
    Check "base: xpcall msg", (InStr(1, CStringA(lua_tostring(L, 2)), "bad", _
        vbBinaryCompare) > 0), ""
    lua_settop L, 0

    '--- load / assert --------------------------------------------------------
    Check "base: exec load", ExecBase(L, _
        "local f = load('return 6*7'); return f()", 1), ""
    CheckL "base: load result", lua_tointegerx(L, -1, 0), 42
    lua_settop L, 0

    Check "base: exec assert", ExecBase(L, "return assert(true, 'ok')", 2), ""
    CheckL "base: assert true", lua_toboolean(L, 1), 1
    Check "base: assert passthrough", (CStringA(lua_tostring(L, 2)) = "ok"), ""
    lua_settop L, 0

    '--- pairs / ipairs -------------------------------------------------------
    Check "base: exec ipairs", ExecBase(L, _
        "local t={10,20}; local s=0" & Chr$(10) & _
        "for i,v in ipairs(t) do s=s+v end" & Chr$(10) & "return s", 1), ""
    CheckL "base: ipairs sum", lua_tointegerx(L, -1, 0), 30
    lua_settop L, 0

    Check "base: exec pairs", ExecBase(L, _
        "local t={a=1,b=2}; local n=0" & Chr$(10) & _
        "for k,v in pairs(t) do n=n+1 end" & Chr$(10) & "return n", 1), ""
    CheckL "base: pairs count", lua_tointegerx(L, -1, 0), 2
    lua_settop L, 0

    '--- getmetatable ---------------------------------------------------------
    Check "base: exec getmetatable", ExecBase(L, _
        "return getmetatable({})", 1), ""
    CheckL "base: getmetatable nil", lua_type(L, -1), LUA_TNIL
    lua_settop L, 0

    '--- IEEE-754 float arithmetic (luai_numdiv/numidiv/nummod) --------------
    ' C yields inf/nan; VB6's own operators raise error 11 instead, which used
    ' to abort the chunk silently (see luaD_rawrunprotected safety net).
    Check "base: exec ieee div", ExecBase(L, _
        "return 1/0, -1/0, 0/0, 1.0%0.0, 1.0//0.0", 5), ""
    Check "base: 1/0 is inf", IsInfValue(lua_tonumberx(L, 1, 0)), ""
    Check "base: -1/0 is -inf", _
        (IsInfValue(lua_tonumberx(L, 2, 0)) And (lua_tonumberx(L, 2, 0) < 0#)), ""
    Check "base: 0/0 is nan", IsNaNValue(lua_tonumberx(L, 3, 0)), ""
    Check "base: 1.0%0.0 is nan", IsNaNValue(lua_tonumberx(L, 4, 0)), ""
    Check "base: 1.0//0.0 is inf", IsInfValue(lua_tonumberx(L, 5, 0)), ""
    lua_settop L, 0

    '--- NaN ordering: every comparison is false, without VB6 Overflow -------
    Check "base: exec nan compare", ExecBase(L, _
        "local nan = 0/0" & Chr$(10) & _
        "return nan < 0, nan <= 0, nan > 0, nan >= 0, nan == nan, nan ~= nan", 6), ""
    CheckL "base: nan lt false", lua_toboolean(L, 1), 0
    CheckL "base: nan le false", lua_toboolean(L, 2), 0
    CheckL "base: nan gt false", lua_toboolean(L, 3), 0
    CheckL "base: nan ge false", lua_toboolean(L, 4), 0
    CheckL "base: nan eq false", lua_toboolean(L, 5), 0
    CheckL "base: nan ne true", lua_toboolean(L, 6), 1
    lua_settop L, 0

    '--- inf/nan special values (luai_numadd/sub/mul/div) --------------------
    Check "base: exec inf specials", ExecBase(L, _
        "local inf = 1/0" & Chr$(10) & _
        "return inf - inf, inf / inf, inf * 0, inf + (-inf)," & Chr$(10) & _
        "1 / inf, (-inf) * (-1)", 6), ""
    Check "base: inf-inf is nan", IsNaNValue(lua_tonumberx(L, 1, 0)), ""
    Check "base: inf/inf is nan", IsNaNValue(lua_tonumberx(L, 2, 0)), ""
    Check "base: inf*0 is nan", IsNaNValue(lua_tonumberx(L, 3, 0)), ""
    Check "base: inf+-inf is nan", IsNaNValue(lua_tonumberx(L, 4, 0)), ""
    Check "base: 1/inf is zero", (lua_tonumberx(L, 5, 0) = 0#), ""
    Check "base: -inf*-1 is inf", IsInfValue(lua_tonumberx(L, 6, 0)), ""
    lua_settop L, 0

    lua_close L
End Sub

Private Sub TestMathLib()
    Dim L As Long
    Dim nm As Long

    L = luaL_newstate()
    Check "mathlib: state", (L <> 0), ""
    If L = 0 Then Exit Sub
    luaopen_base L
    lua_settop L, 0
    luaopen_math L
    nm = AllocCStringA("math")
    lua_setglobal L, nm
    MemFree nm
    lua_settop L, 0

    '--- abs / floor / ceil ---------------------------------------------------
    Check "mathlib: exec abs", ExecBase(L, _
        "return math.abs(-3), math.abs(-3.5), math.abs(3)", 3), ""
    CheckL "mathlib: abs integer", lua_tointegerx(L, 1, 0), 3
    CheckD "mathlib: abs float", lua_tonumberx(L, 2, 0), 3.5
    CheckL "mathlib: abs positive", lua_tointegerx(L, 3, 0), 3
    lua_settop L, 0

    Check "mathlib: exec floor/ceil", ExecBase(L, _
        "return math.floor(2.7), math.ceil(2.2), math.floor(-2.5)", 3), ""
    CheckL "mathlib: floor", lua_tointegerx(L, 1, 0), 2
    CheckL "mathlib: ceil", lua_tointegerx(L, 2, 0), 3
    CheckL "mathlib: floor negative", lua_tointegerx(L, 3, 0), -3
    lua_settop L, 0

    '--- fmod / modf ----------------------------------------------------------
    Check "mathlib: exec fmod", ExecBase(L, _
        "return math.fmod(7,3), math.fmod(-7,3), math.fmod(7.5,2)", 3), ""
    CheckL "mathlib: fmod int", lua_tointegerx(L, 1, 0), 1
    CheckL "mathlib: fmod negative", lua_tointegerx(L, 2, 0), -1
    CheckD "mathlib: fmod float", lua_tonumberx(L, 3, 0), 1.5
    lua_settop L, 0

    Check "mathlib: exec modf", ExecBase(L, _
        "local a,b = math.modf(3.75); return a,b", 2), ""
    CheckL "mathlib: modf int part", lua_tointegerx(L, 1, 0), 3
    CheckD "mathlib: modf frac part", lua_tonumberx(L, 2, 0), 0.75
    lua_settop L, 0

    '--- min / max / type / tointeger ----------------------------------------
    Check "mathlib: exec minmax", ExecBase(L, _
        "return math.max(1,5,3), math.min(1,5,3)", 2), ""
    CheckL "mathlib: max", lua_tointegerx(L, 1, 0), 5
    CheckL "mathlib: min", lua_tointegerx(L, 2, 0), 1
    lua_settop L, 0

    Check "mathlib: exec type", ExecBase(L, _
        "return math.type(1), math.type(1.0), type(math.type('x'))", 3), ""
    Check "mathlib: type integer", (CStringA(lua_tostring(L, 1)) = "integer"), ""
    Check "mathlib: type float", (CStringA(lua_tostring(L, 2)) = "float"), ""
    Check "mathlib: type nonnumber", (CStringA(lua_tostring(L, 3)) = "nil"), ""
    lua_settop L, 0

    Check "mathlib: exec tointeger", ExecBase(L, _
        "return math.tointeger(10.0), type(math.tointeger(10.5)), math.tointeger('12')", 3), ""
    CheckL "mathlib: tointeger float", lua_tointegerx(L, 1, 0), 10
    Check "mathlib: tointeger rejects frac", (CStringA(lua_tostring(L, 2)) = "nil"), ""
    CheckL "mathlib: tointeger string", lua_tointegerx(L, 3, 0), 12
    lua_settop L, 0

    '--- ult / sqrt / logs ----------------------------------------------------
    Check "mathlib: exec ult", ExecBase(L, _
        "return math.ult(1,-1), math.ult(-1,1), math.ult(0,-1)", 3), ""
    CheckL "mathlib: ult 1 < 0xFFFFFFFF", lua_toboolean(L, 1), 1
    CheckL "mathlib: ult max < 1 false", lua_toboolean(L, 2), 0
    CheckL "mathlib: ult 0 < 0xFFFFFFFF", lua_toboolean(L, 3), 1
    lua_settop L, 0

    Check "mathlib: exec sqrt", ExecBase(L, "return math.sqrt(81)", 1), ""
    CheckD "mathlib: sqrt", lua_tonumberx(L, 1, 0), 9#
    lua_settop L, 0

    Check "mathlib: exec logs", ExecBase(L, _
        "return math.log(8,2), math.log(100,10), math.log(math.exp(1))", 3), ""
    CheckD "mathlib: log base 2", lua_tonumberx(L, 1, 0), 3#
    CheckD "mathlib: log base 10", lua_tonumberx(L, 2, 0), 2#
    CheckD "mathlib: log natural", lua_tonumberx(L, 3, 0), 1#
    lua_settop L, 0

    '--- trig / exp / deg / rad ----------------------------------------------
    Check "mathlib: exec trig", ExecBase(L, _
        "return math.sin(0), math.cos(0), math.tan(0), math.exp(0)", 4), ""
    CheckD "mathlib: sin 0", lua_tonumberx(L, 1, 0), 0#
    CheckD "mathlib: cos 0", lua_tonumberx(L, 2, 0), 1#
    CheckD "mathlib: tan 0", lua_tonumberx(L, 3, 0), 0#
    CheckD "mathlib: exp 0", lua_tonumberx(L, 4, 0), 1#
    lua_settop L, 0

    Check "mathlib: exec deg/rad", ExecBase(L, _
        "return math.deg(math.pi), math.rad(180)", 2), ""
    CheckD "mathlib: deg pi", lua_tonumberx(L, 1, 0), 180#
    CheckD "mathlib: rad 180", lua_tonumberx(L, 2, 0), 3.141592653589793
    lua_settop L, 0

    '--- constants ------------------------------------------------------------
    Check "mathlib: exec constants", ExecBase(L, _
        "return math.huge, math.maxinteger, math.mininteger, math.pi", 4), ""
    Check "mathlib: huge", (lua_tonumberx(L, 1, 0) > 1E+308), ""
    CheckI64 "mathlib: maxinteger", lua_tointegerx64(L, 2, 0), I64Max()
    CheckI64 "mathlib: mininteger", lua_tointegerx64(L, 3, 0), I64Min()
    CheckD "mathlib: pi", lua_tonumberx(L, 4, 0), 3.141592653589793
    lua_settop L, 0

    Check "mathlib: exec abs mininteger", ExecBase(L, _
        "return math.abs(math.mininteger)", 1), ""
    CheckI64 "mathlib: abs mininteger wraps", lua_tointegerx64(L, 1, 0), I64Min()
    lua_settop L, 0

    '--- random ---------------------------------------------------------------
    Check "mathlib: exec randomseed", ExecBase(L, _
        "local a,b = math.randomseed(12,34); return a,b", 2), ""
    CheckL "mathlib: seed n1", lua_tointegerx(L, 1, 0), 12
    CheckL "mathlib: seed n2", lua_tointegerx(L, 2, 0), 34
    lua_settop L, 0

    Check "mathlib: exec random repeat", ExecBase(L, _
        "math.randomseed(42,7)" & Chr$(10) & _
        "local a,b,c = math.random(1,100), math.random(1,100), math.random(1,100)" & Chr$(10) & _
        "math.randomseed(42,7)" & Chr$(10) & _
        "local d,e,f = math.random(1,100), math.random(1,100), math.random(1,100)" & Chr$(10) & _
        "return a==d and b==e and c==f, a>=1 and a<=100", 2), ""
    CheckL "mathlib: random deterministic", lua_toboolean(L, 1), 1
    CheckL "mathlib: random in range", lua_toboolean(L, 2), 1
    lua_settop L, 0

    Check "mathlib: exec random float", ExecBase(L, _
        "return math.random()", 1), ""
    Dim rf As Double
    rf = lua_tonumberx(L, 1, 0)
    Check "mathlib: random float range", (rf >= 0# And rf < 1#), CStr(rf)
    lua_settop L, 0

    Check "mathlib: exec random zero", ExecBase(L, _
        "return math.type(math.random(0))", 1), ""
    Check "mathlib: random(0) integer", (CStringA(lua_tostring(L, 1)) = "integer"), ""
    lua_settop L, 0

    Check "mathlib: exec random bounds", ExecBase(L, _
        "return math.random(5,5), math.random(1)", 2), ""
    CheckL "mathlib: random singleton", lua_tointegerx(L, 1, 0), 5
    Dim r1 As Long
    r1 = lua_tointegerx(L, 2, 0)
    Check "mathlib: random upper bound", (r1 >= 1 And r1 <= 2147483647), CStr(r1)
    lua_settop L, 0

    lua_close L
End Sub

Private Sub TestStrLib()
    Dim L As Long
    Dim nm As Long

    L = luaL_newstate()
    Check "strlib: state", (L <> 0), ""
    If L = 0 Then Exit Sub
    luaopen_base L
    lua_settop L, 0
    luaopen_string L
    nm = AllocCStringA("string")
    lua_setglobal L, nm
    MemFree nm
    lua_settop L, 0

    '--- basic operations -----------------------------------------------------
    Check "strlib: exec len", ExecBase(L, _
        "return string.len('hello'), #'hello'", 2), ""
    CheckL "strlib: len", lua_tointegerx(L, 1, 0), 5
    CheckL "strlib: length op", lua_tointegerx(L, 2, 0), 5
    lua_settop L, 0

    Check "strlib: exec sub", ExecBase(L, _
        "return string.sub('hello',2,4), string.sub('hello',-3), string.sub('hello',10)", 3), ""
    Check "strlib: sub middle", (CStringA(lua_tostring(L, 1)) = "ell"), ""
    Check "strlib: sub negative", (CStringA(lua_tostring(L, 2)) = "llo"), ""
    Check "strlib: sub past end", (CStringA(lua_tostring(L, 3)) = ""), ""
    lua_settop L, 0

    Check "strlib: exec metatable probe", ExecBase(L, _
        "local mt = getmetatable('') return mt ~= nil, type(mt.__index)", 2), ""
    CheckL "strlib: string metatable exists", lua_toboolean(L, 1), 1
    Check "strlib: string metatable index", (CStringA(lua_tostring(L, 2)) = "table"), _
        CStringA(lua_tostring(L, 2))
    lua_settop L, 0

    Check "strlib: exec protected index", ExecBase(L, _
        "local ok, e = pcall(function() return ('hello').sub end) return ok, tostring(e)", 2), ""
    CheckL "strlib: protected index ok", lua_toboolean(L, 1), 1
    lua_settop L, 0

    Check "strlib: exec string index", ExecBase(L, _
        "local f = ('hello').sub return type(f)", 1), ""
    Check "strlib: string index type", (CStringA(lua_tostring(L, 1)) = "function"), _
        CStringA(lua_tostring(L, 1))
    lua_settop L, 0

    Check "strlib: exec method sub", ExecBase(L, _
        "return ('hello'):sub(2,4), ('hello'):sub(-3), ('hello'):sub(10)", 3), ""
    Check "strlib: method sub middle", (CStringA(lua_tostring(L, 1)) = "ell"), _
        CStringA(lua_tostring(L, 1))
    Check "strlib: method sub negative", (CStringA(lua_tostring(L, 2)) = "llo"), _
        CStringA(lua_tostring(L, 2))
    Check "strlib: method sub past end", (CStringA(lua_tostring(L, 3)) = ""), _
        CStringA(lua_tostring(L, 3))
    lua_settop L, 0

    Check "strlib: exec case/reverse", ExecBase(L, _
        "return ('AbC'):reverse(), ('AbC'):lower(), ('abc'):upper()", 3), ""
    Check "strlib: reverse", (CStringA(lua_tostring(L, 1)) = "CbA"), _
        CStringA(lua_tostring(L, 1))
    Check "strlib: lower", (CStringA(lua_tostring(L, 2)) = "abc"), _
        CStringA(lua_tostring(L, 2))
    Check "strlib: upper", (CStringA(lua_tostring(L, 3)) = "ABC"), _
        CStringA(lua_tostring(L, 3))
    lua_settop L, 0

    Check "strlib: exec rep", ExecBase(L, _
        "return ('ab'):rep(3), ('ab'):rep(3,'-'), ('x'):rep(0)", 3), ""
    Check "strlib: rep", (CStringA(lua_tostring(L, 1)) = "ababab"), ""
    Check "strlib: rep separator", (CStringA(lua_tostring(L, 2)) = "ab-ab-ab"), ""
    Check "strlib: rep zero", (CStringA(lua_tostring(L, 3)) = ""), ""
    lua_settop L, 0

    Check "strlib: exec byte/char", ExecBase(L, _
        "local a,b = ('ABC'):byte(1,2)" & Chr$(10) & _
        "return ('ABC'):byte(1), ('ABC'):byte(2), a, b, string.char(65,66,67)", 5), ""
    CheckL "strlib: byte 1", lua_tointegerx(L, 1, 0), 65
    CheckL "strlib: byte 2", lua_tointegerx(L, 2, 0), 66
    CheckL "strlib: byte range first", lua_tointegerx(L, 3, 0), 65
    CheckL "strlib: byte range second", lua_tointegerx(L, 4, 0), 66
    Check "strlib: char", (CStringA(lua_tostring(L, 5)) = "ABC"), _
        CStringA(lua_tostring(L, 5))
    lua_settop L, 0

    '--- find / match ---------------------------------------------------------
    Check "strlib: exec find plain", ExecBase(L, _
        "local a,b = ('hello world'):find('world')" & Chr$(10) & _
        "return a, b, ('hello'):find('xyz')", 3), ""
    CheckL "strlib: find start", lua_tointegerx(L, 1, 0), 7
    CheckL "strlib: find end", lua_tointegerx(L, 2, 0), 11
    CheckL "strlib: find missing", lua_type(L, 3), LUA_TNIL
    lua_settop L, 0

    Check "strlib: exec find pattern", ExecBase(L, _
        "return ('hello'):find('(l+)')", 3), ""
    CheckL "strlib: find p start", lua_tointegerx(L, 1, 0), 3
    CheckL "strlib: find p end", lua_tointegerx(L, 2, 0), 4
    Check "strlib: find p capture", (CStringA(lua_tostring(L, 3)) = "ll"), ""
    lua_settop L, 0

    Check "strlib: exec match", ExecBase(L, _
        "return ('key=value'):match('(%w+)=(%w+)')", 2), ""
    Check "strlib: match key", (CStringA(lua_tostring(L, 1)) = "key"), ""
    Check "strlib: match value", (CStringA(lua_tostring(L, 2)) = "value"), ""
    lua_settop L, 0

    Check "strlib: exec position captures", ExecBase(L, _
        "return ('abc'):match('()b()')", 2), ""
    CheckL "strlib: pos capture 1", lua_tointegerx(L, 1, 0), 2
    CheckL "strlib: pos capture 2", lua_tointegerx(L, 2, 0), 3
    lua_settop L, 0

    Check "strlib: exec balance", ExecBase(L, _
        "return ('(a(b)c)'):match('%b()'), ('THE (quick) fox'):find('%f[%a]%a+')", 3), ""
    Check "strlib: balanced", (CStringA(lua_tostring(L, 1)) = "(a(b)c)"), ""
    CheckL "strlib: frontier start", lua_tointegerx(L, 2, 0), 1
    CheckL "strlib: frontier end", lua_tointegerx(L, 3, 0), 3
    lua_settop L, 0

    '--- gmatch / gsub --------------------------------------------------------
    Check "strlib: exec gmatch", ExecBase(L, _
        "local s='' for w in ('a,b,c'):gmatch('[^,]+') do s=s..w..'|' end return s", 1), ""
    Check "strlib: gmatch words", (CStringA(lua_tostring(L, 1)) = "a|b|c|"), ""
    lua_settop L, 0

    Check "strlib: exec gsub string", ExecBase(L, _
        "return ('hello world'):gsub('o','0')", 2), ""
    Check "strlib: gsub text", (CStringA(lua_tostring(L, 1)) = "hell0 w0rld"), ""
    CheckL "strlib: gsub count", lua_tointegerx(L, 2, 0), 2
    lua_settop L, 0

    Check "strlib: exec gsub backref", ExecBase(L, _
        "return ('hello'):gsub('(l+)','<%1>')", 2), ""
    Check "strlib: gsub backref text", (CStringA(lua_tostring(L, 1)) = "he<ll>o"), ""
    CheckL "strlib: gsub backref count", lua_tointegerx(L, 2, 0), 1
    lua_settop L, 0

    Check "strlib: exec gsub function", ExecBase(L, _
        "return ('abc'):gsub('%a', function(c) return c:upper() end)", 2), ""
    Check "strlib: gsub function text", (CStringA(lua_tostring(L, 1)) = "ABC"), ""
    CheckL "strlib: gsub function count", lua_tointegerx(L, 2, 0), 3
    lua_settop L, 0

    Check "strlib: exec gsub table", ExecBase(L, _
        "return ('ab'):gsub('%a', {a='X', b='Y'})", 2), ""
    Check "strlib: gsub table text", (CStringA(lua_tostring(L, 1)) = "XY"), ""
    CheckL "strlib: gsub table count", lua_tointegerx(L, 2, 0), 2
    lua_settop L, 0

    Check "strlib: exec gsub limit", ExecBase(L, _
        "return ('aaa'):gsub('a','b',2)", 2), ""
    Check "strlib: gsub limit text", (CStringA(lua_tostring(L, 1)) = "bba"), ""
    CheckL "strlib: gsub limit count", lua_tointegerx(L, 2, 0), 2
    lua_settop L, 0

    '--- format ---------------------------------------------------------------
    Check "strlib: exec format ints", ExecBase(L, _
        "return string.format('%d %i %x %X %o %u', -42, 42, 255, 255, 8, 42)", 1), ""
    Check "strlib: format ints", _
        (CStringA(lua_tostring(L, 1)) = "-42 42 ff FF 10 42"), CStringA(lua_tostring(L, 1))
    lua_settop L, 0

    Check "strlib: exec format flags", ExecBase(L, _
        "return string.format('%05d|%-5d|%+.2f', 42, 42, 3.14159)", 1), ""
    Check "strlib: format flags", _
        (CStringA(lua_tostring(L, 1)) = "00042|42   |+3.14"), CStringA(lua_tostring(L, 1))
    lua_settop L, 0

    Check "strlib: exec format cs", ExecBase(L, _
        "return string.format('%c%c', 65, 66), string.format('%s', 'hi'), string.format('%5s','hi')", 3), ""
    Check "strlib: format c", (CStringA(lua_tostring(L, 1)) = "AB"), ""
    Check "strlib: format s", (CStringA(lua_tostring(L, 2)) = "hi"), ""
    Check "strlib: format s width", (CStringA(lua_tostring(L, 3)) = "   hi"), ""
    lua_settop L, 0

    Check "strlib: exec format q", ExecBase(L, _
        "return string.format('%q', 'abc'), string.format('%q', 5), string.format('%q', nil)", 3), ""
    Check "strlib: format q string", (CStringA(lua_tostring(L, 1)) = """abc"""), _
        CStringA(lua_tostring(L, 1))
    Check "strlib: format q integer", (CStringA(lua_tostring(L, 2)) = "5"), ""
    Check "strlib: format q nil", (CStringA(lua_tostring(L, 3)) = "nil"), ""
    lua_settop L, 0

    Check "strlib: exec format a", ExecBase(L, _
        "return string.format('%a', 8.0), string.format('%a', 1.0), string.format('%.3g', 3.14159)", 3), ""
    Check "strlib: format hex float 8", (CStringA(lua_tostring(L, 1)) = "0x1p+3"), _
        CStringA(lua_tostring(L, 1))
    Check "strlib: format hex float 1", (CStringA(lua_tostring(L, 2)) = "0x1p+0"), _
        CStringA(lua_tostring(L, 2))
    Check "strlib: format g", (CStringA(lua_tostring(L, 3)) = "3.14"), _
        CStringA(lua_tostring(L, 3))
    lua_settop L, 0

    '--- pack / unpack --------------------------------------------------------
    Check "strlib: exec pack int", ExecBase(L, _
        "return string.pack('i4', 100):byte(1,4)", 4), ""
    CheckL "strlib: pack i4 b1", lua_tointegerx(L, 1, 0), 100
    CheckL "strlib: pack i4 b2", lua_tointegerx(L, 2, 0), 0
    CheckL "strlib: pack i4 b3", lua_tointegerx(L, 3, 0), 0
    CheckL "strlib: pack i4 b4", lua_tointegerx(L, 4, 0), 0
    lua_settop L, 0

    Check "strlib: exec pack big endian", ExecBase(L, _
        "return string.pack('>i2', 258):byte(1,2)", 2), ""
    CheckL "strlib: pack be high", lua_tointegerx(L, 1, 0), 1
    CheckL "strlib: pack be low", lua_tointegerx(L, 2, 0), 2
    lua_settop L, 0

    Check "strlib: exec unpack int", ExecBase(L, _
        "return string.unpack('i4', string.pack('i4', -1))", 2), ""
    CheckL "strlib: unpack negative", lua_tointegerx(L, 1, 0), -1
    CheckL "strlib: unpack next pos", lua_tointegerx(L, 2, 0), 5
    lua_settop L, 0

    Check "strlib: exec unpack unsigned", ExecBase(L, _
        "return string.unpack('<I2', string.pack('<I2', 65535))", 2), ""
    CheckL "strlib: unpack unsigned value", lua_tointegerx(L, 1, 0), 65535
    CheckL "strlib: unpack unsigned pos", lua_tointegerx(L, 2, 0), 3
    lua_settop L, 0

    Check "strlib: exec pack string", ExecBase(L, _
        "local p=string.pack('s1','abc')" & Chr$(10) & _
        "local a,b = p:byte(1,4)" & Chr$(10) & _
        "local u, upos = string.unpack('s1', p)" & Chr$(10) & _
        "return a, b, u, upos", 4), ""
    CheckL "strlib: pack s length", lua_tointegerx(L, 1, 0), 3
    CheckL "strlib: pack s byte", lua_tointegerx(L, 2, 0), 97
    Check "strlib: unpack s", (CStringA(lua_tostring(L, 3)) = "abc"), _
        CStringA(lua_tostring(L, 3))
    CheckL "strlib: unpack s pos", lua_tointegerx(L, 4, 0), 5
    lua_settop L, 0

    Check "strlib: exec pack z", ExecBase(L, _
        "local p=string.pack('z','abc')" & Chr$(10) & _
        "local z, zpos = string.unpack('z', p)" & Chr$(10) & _
        "return p:byte(4), z, zpos", 3), ""
    CheckL "strlib: pack z last", lua_tointegerx(L, 1, 0), 0
    Check "strlib: unpack z", (CStringA(lua_tostring(L, 2)) = "abc"), _
        CStringA(lua_tostring(L, 2))
    CheckL "strlib: unpack z pos", lua_tointegerx(L, 3, 0), 5
    lua_settop L, 0

    Check "strlib: exec pack float", ExecBase(L, _
        "return string.unpack('n', string.pack('n', 1.5)), string.packsize('n')", 2), ""
    CheckD "strlib: pack float value", lua_tonumberx(L, 1, 0), 1.5
    CheckL "strlib: pack float size", lua_tointegerx(L, 2, 0), 8
    lua_settop L, 0

    Check "strlib: exec pack align", ExecBase(L, _
        "return string.packsize('!8 i1 i8'), string.packsize('i4i8')", 2), ""
    CheckL "strlib: packsize align", lua_tointegerx(L, 1, 0), 16
    CheckL "strlib: packsize plain", lua_tointegerx(L, 2, 0), 12
    lua_settop L, 0

    '--- dump / load ----------------------------------------------------------
    Check "strlib: exec dump/load", ExecBase(L, _
        "local f = function(a) return a*2 end" & Chr$(10) & _
        "local s = string.dump(f)" & Chr$(10) & _
        "local g = assert(load(s))" & Chr$(10) & _
        "return g(21), type(s), #s > 0", 3), ""
    CheckL "strlib: dumped function result", lua_tointegerx(L, 1, 0), 42
    Check "strlib: dump type", (CStringA(lua_tostring(L, 2)) = "string"), ""
    CheckL "strlib: dump nonempty", lua_toboolean(L, 3), 1
    lua_settop L, 0

    '--- string arithmetic metamethods ---------------------------------------
    Check "strlib: exec string arithmetic", ExecBase(L, _
        "return '10'+5, '3'*'4', '7'//'2', '7'%'2', -'5'", 5), ""
    CheckL "strlib: add strings", lua_tointegerx(L, 1, 0), 15
    CheckL "strlib: mul strings", lua_tointegerx(L, 2, 0), 12
    CheckL "strlib: idiv strings", lua_tointegerx(L, 3, 0), 3
    CheckL "strlib: mod strings", lua_tointegerx(L, 4, 0), 1
    CheckL "strlib: unm string", lua_tointegerx(L, 5, 0), -5
    lua_settop L, 0

    lua_close L
End Sub

Private Sub TestOSLib()
    Dim L As Long
    Dim nm As Long

    L = luaL_newstate()
    Check "oslib: state", (L <> 0), ""
    If L = 0 Then Exit Sub
    luaopen_base L
    lua_settop L, 0
    luaopen_os L
    nm = AllocCStringA("os")
    lua_setglobal L, nm
    MemFree nm
    lua_settop L, 0

    Check "oslib: exec time/clock", ExecBase(L, _
        "return os.time() > 0, os.clock() >= 0, type(os.clock())", 3), ""
    CheckL "oslib: time positive", lua_toboolean(L, 1), 1
    CheckL "oslib: clock non-negative", lua_toboolean(L, 2), 1
    Check "oslib: clock type", (CStringA(lua_tostring(L, 3)) = "number"), ""
    lua_settop L, 0

    Check "oslib: exec date table", ExecBase(L, _
        "local t = os.date('*t')" & Chr$(10) & _
        "return t.year >= 1970, t.month >= 1 and t.month <= 12," & Chr$(10) & _
        "t.day >= 1 and t.day <= 31, t.hour >= 0 and t.hour <= 23," & Chr$(10) & _
        "t.min >= 0 and t.min <= 59, t.sec >= 0 and t.sec <= 60," & Chr$(10) & _
        "t.wday >= 1 and t.wday <= 7, t.yday >= 1 and t.yday <= 366", 8), ""
    Dim k As Long
    For k = 1 To 8
        CheckL "oslib: date field " & CStr(k), lua_toboolean(L, k), 1
    Next k
    lua_settop L, 0

    Check "oslib: exec date format", ExecBase(L, _
        "local s = os.date('%Y') return #s, tonumber(s) >= 1970", 2), ""
    CheckL "oslib: year length", lua_tointegerx(L, 1, 0), 4
    CheckL "oslib: year value", lua_toboolean(L, 2), 1
    lua_settop L, 0

    Check "oslib: exec time roundtrip", ExecBase(L, _
        "local t = os.time{year=2000, month=1, day=1, hour=12}" & Chr$(10) & _
        "local d = os.date('*t', t)" & Chr$(10) & _
        "return d.year, d.month, d.day, d.hour", 4), ""
    CheckL "oslib: roundtrip year", lua_tointegerx(L, 1, 0), 2000
    CheckL "oslib: roundtrip month", lua_tointegerx(L, 2, 0), 1
    CheckL "oslib: roundtrip day", lua_tointegerx(L, 3, 0), 1
    CheckL "oslib: roundtrip hour", lua_tointegerx(L, 4, 0), 12
    lua_settop L, 0

    Check "oslib: exec difftime", ExecBase(L, _
        "local a = os.time{year=2000, month=1, day=1, hour=12}" & Chr$(10) & _
        "local b = a + 3600 return os.difftime(b, a)", 1), ""
    CheckD "oslib: difftime", lua_tonumberx(L, 1, 0), 3600#
    lua_settop L, 0

    Check "oslib: exec getenv", ExecBase(L, _
        "return os.getenv('PATH') ~= nil, os.getenv('__NO_SUCH_VAR_XYZ__')", 2), ""
    CheckL "oslib: PATH exists", lua_toboolean(L, 1), 1
    CheckL "oslib: missing env is nil", lua_type(L, 2), LUA_TNIL
    lua_settop L, 0

    Check "oslib: exec tmpname", ExecBase(L, _
        "local n = os.tmpname() return type(n), #n > 0", 2), ""
    Check "oslib: tmpname type", (CStringA(lua_tostring(L, 1)) = "string"), ""
    CheckL "oslib: tmpname nonempty", lua_toboolean(L, 2), 1
    lua_settop L, 0

    Check "oslib: exec remove missing", ExecBase(L, _
        "local ok, e = os.remove('__no_such_file_xyz__.tmp')" & Chr$(10) & _
        "return ok, type(e)", 2), ""
    CheckL "oslib: remove missing nil", lua_type(L, 1), LUA_TNIL
    Check "oslib: remove missing error", (CStringA(lua_tostring(L, 2)) = "string"), ""
    lua_settop L, 0

    Check "oslib: exec rename missing", ExecBase(L, _
        "local ok, e = os.rename('__no_such_a__.tmp', '__no_such_b__.tmp')" & Chr$(10) & _
        "return ok, type(e)", 2), ""
    CheckL "oslib: rename missing nil", lua_type(L, 1), LUA_TNIL
    Check "oslib: rename missing error", (CStringA(lua_tostring(L, 2)) = "string"), ""
    lua_settop L, 0

    Check "oslib: exec setlocale", ExecBase(L, _
        "local s = os.setlocale()" & Chr$(10) & _
        "local c = os.setlocale('C')" & Chr$(10) & _
        "return type(s), s ~= nil, c", 3), ""
    Check "oslib: locale type", (CStringA(lua_tostring(L, 1)) = "string"), _
        CStringA(lua_tostring(L, 1))
    CheckL "oslib: locale non-nil", lua_toboolean(L, 2), 1
    Check "oslib: locale C", (CStringA(lua_tostring(L, 3)) = "C"), _
        CStringA(lua_tostring(L, 3))
    lua_settop L, 0

    Check "oslib: exec execute probe", ExecBase(L, _
        "return type(os.execute())", 1), ""
    Check "oslib: execute boolean", (CStringA(lua_tostring(L, 1)) = "boolean"), _
        CStringA(lua_tostring(L, 1))
    lua_settop L, 0

    Check "oslib: exec invalid spec", ExecBase(L, _
        "local ok, e = pcall(os.date, '%Q') return ok, type(e)", 2), ""
    CheckL "oslib: invalid spec fails", lua_toboolean(L, 1), 0
    Check "oslib: invalid spec message", (CStringA(lua_tostring(L, 2)) = "string"), ""
    lua_settop L, 0

    Check "oslib: exec missing field", ExecBase(L, _
        "local ok = pcall(os.time, {year=2000}) return ok", 1), ""
    CheckL "oslib: missing field fails", lua_toboolean(L, 1), 0
    lua_settop L, 0

    Check "oslib: exec utc format", ExecBase(L, _
        "local t = os.time{year=2000, month=6, day=15, hour=12}" & Chr$(10) & _
        "return #os.date('!%Y-%m-%d', t)", 1), ""
    CheckL "oslib: utc format length", lua_tointegerx(L, 1, 0), 10
    lua_settop L, 0

    lua_close L
End Sub

Private Sub TestIOLib()
    Dim L As Long
    Dim nm As Long

    L = luaL_newstate()
    Check "iolib: state", (L <> 0), ""
    If L = 0 Then Exit Sub
    luaopen_base L
    lua_settop L, 0
    nm = AllocCStringA("io")
    luaopen_io L
    lua_setglobal L, nm
    MemFree nm
    lua_settop L, 0
    nm = AllocCStringA("os")
    luaopen_os L
    lua_setglobal L, nm
    MemFree nm
    lua_settop L, 0

    '--- standard streams -----------------------------------------------------
    ' The executable is GUI-subsystem, so msvcrt's stdin/stdout/stderr may be
    ' unopened (_file = -2). The port then falls back to CONIN$/CONOUT$ or a
    ' temporary file, so the handles must always be non-NULL and usable.
    Check "iolib: stdin stream", (crt_stdstream(0) <> 0), ""
    Check "iolib: stdout stream", (crt_stdstream(1) <> 0), ""
    Check "iolib: stderr stream", (crt_stdstream(2) <> 0), ""
    Check "iolib: stdin fd valid", (crt_fileno(crt_stdstream(0)) >= 0), _
        CStr(crt_fileno(crt_stdstream(0)))
    Check "iolib: stdout fd valid", (crt_fileno(crt_stdstream(1)) >= 0), _
        CStr(crt_fileno(crt_stdstream(1)))
    Check "iolib: stderr fd valid", (crt_fileno(crt_stdstream(2)) >= 0), _
        CStr(crt_fileno(crt_stdstream(2)))

    Check "iolib: exec std types", ExecBase(L, _
        "return io.type(io.stdin), io.type(io.stdout), io.type(io.stderr)," & Chr$(10) & _
        "io.type(1)", 4), ""
    Check "iolib: stdin type", (CStringA(lua_tostring(L, 1)) = "file"), ""
    Check "iolib: stdout type", (CStringA(lua_tostring(L, 2)) = "file"), ""
    Check "iolib: stderr type", (CStringA(lua_tostring(L, 3)) = "file"), ""
    CheckL "iolib: non-file type nil", lua_type(L, 4), LUA_TNIL
    lua_settop L, 0

    '--- tmpfile read/write ---------------------------------------------------
    Check "iolib: exec tmpfile lines", ExecBase(L, _
        "local f = assert(io.tmpfile())" & Chr$(10) & _
        "f:write('hello\nworld\n')" & Chr$(10) & _
        "f:seek('set')" & Chr$(10) & _
        "local a = f:read('l')" & Chr$(10) & _
        "local b = f:read('L')" & Chr$(10) & _
        "local c = f:read('a')" & Chr$(10) & _
        "f:close()" & Chr$(10) & _
        "return a, b, c", 3), ""
    Check "iolib: read line", (CStringA(lua_tostring(L, 1)) = "hello"), _
        CStringA(lua_tostring(L, 1))
    Check "iolib: read line with eol", (CStringA(lua_tostring(L, 2)) = "world" & Chr$(10)), _
        CStringA(lua_tostring(L, 2))
    Check "iolib: read all at eof", (CStringA(lua_tostring(L, 3)) = ""), _
        CStringA(lua_tostring(L, 3))
    lua_settop L, 0

    Check "iolib: exec read number", ExecBase(L, _
        "local f = io.tmpfile()" & Chr$(10) & _
        "f:write('  3.5 42 abc')" & Chr$(10) & _
        "f:seek('set')" & Chr$(10) & _
        "local a = f:read('n')" & Chr$(10) & _
        "local b = f:read('n')" & Chr$(10) & _
        "local c = f:read('n')" & Chr$(10) & _
        "f:close()" & Chr$(10) & _
        "return a, b, type(c)", 3), ""
    CheckD "iolib: read float", lua_tonumberx(L, 1, 0), 3.5
    CheckL "iolib: read integer", lua_tointegerx(L, 2, 0), 42
    Check "iolib: read invalid number nil", (CStringA(lua_tostring(L, 3)) = "nil"), _
        CStringA(lua_tostring(L, 3))
    lua_settop L, 0

    Check "iolib: exec read count", ExecBase(L, _
        "local f = io.tmpfile()" & Chr$(10) & _
        "f:write('abcdef')" & Chr$(10) & _
        "f:seek('set')" & Chr$(10) & _
        "local a = f:read(3)" & Chr$(10) & _
        "local b = f:read(0)" & Chr$(10) & _
        "local c = f:read(10)" & Chr$(10) & _
        "f:close()" & Chr$(10) & _
        "return a, b, c", 3), ""
    Check "iolib: read 3", (CStringA(lua_tostring(L, 1)) = "abc"), _
        CStringA(lua_tostring(L, 1))
    Check "iolib: read 0", (CStringA(lua_tostring(L, 2)) = ""), _
        CStringA(lua_tostring(L, 2))
    Check "iolib: read remaining", (CStringA(lua_tostring(L, 3)) = "def"), _
        CStringA(lua_tostring(L, 3))
    lua_settop L, 0

    Check "iolib: exec write numbers", ExecBase(L, _
        "local f = io.tmpfile()" & Chr$(10) & _
        "f:write(42, ':', 3.5)" & Chr$(10) & _
        "f:seek('set')" & Chr$(10) & _
        "local s = f:read('a')" & Chr$(10) & _
        "f:close()" & Chr$(10) & _
        "return s", 1), ""
    Check "iolib: numeric write", (CStringA(lua_tostring(L, 1)) = "42:3.5"), _
        CStringA(lua_tostring(L, 1))
    lua_settop L, 0

    Check "iolib: exec seek", ExecBase(L, _
        "local f = io.tmpfile()" & Chr$(10) & _
        "f:write('abcdef')" & Chr$(10) & _
        "local a = f:seek('set')" & Chr$(10) & _
        "local b = f:seek('cur', 3)" & Chr$(10) & _
        "local c = f:seek('end')" & Chr$(10) & _
        "f:close()" & Chr$(10) & _
        "return a, b, c", 3), ""
    CheckL "iolib: seek set", lua_tointegerx(L, 1, 0), 0
    CheckL "iolib: seek cur", lua_tointegerx(L, 2, 0), 3
    CheckL "iolib: seek end", lua_tointegerx(L, 3, 0), 6
    lua_settop L, 0

    Check "iolib: exec closed type", ExecBase(L, _
        "local f = io.tmpfile()" & Chr$(10) & _
        "f:close()" & Chr$(10) & _
        "return io.type(f), tostring(f)", 2), ""
    Check "iolib: closed file type", (CStringA(lua_tostring(L, 1)) = "closed file"), _
        CStringA(lua_tostring(L, 1))
    Check "iolib: closed tostring", (CStringA(lua_tostring(L, 2)) = "file (closed)"), _
        CStringA(lua_tostring(L, 2))
    lua_settop L, 0

    Check "iolib: exec open file", ExecBase(L, _
        "local f = assert(io.open('lua548vb6_iotest.tmp', 'w'))" & Chr$(10) & _
        "f:write('line1\nline2\n')" & Chr$(10) & _
        "f:close()" & Chr$(10) & _
        "local g = assert(io.open('lua548vb6_iotest.tmp', 'r'))" & Chr$(10) & _
        "local a = g:read('l')" & Chr$(10) & _
        "local b = g:read('l')" & Chr$(10) & _
        "g:close()" & Chr$(10) & _
        "local removed = os.remove('lua548vb6_iotest.tmp')" & Chr$(10) & _
        "return a, b, removed", 3), ""
    Check "iolib: file line 1", (CStringA(lua_tostring(L, 1)) = "line1"), _
        CStringA(lua_tostring(L, 1))
    Check "iolib: file line 2", (CStringA(lua_tostring(L, 2)) = "line2"), _
        CStringA(lua_tostring(L, 2))
    CheckL "iolib: file removed", lua_toboolean(L, 3), 1
    lua_settop L, 0

    Check "iolib: exec io.lines", ExecBase(L, _
        "local f = assert(io.open('lua548vb6_iotest.tmp', 'w'))" & Chr$(10) & _
        "f:write('a\nb\nc\n')" & Chr$(10) & _
        "f:close()" & Chr$(10) & _
        "local t = {}" & Chr$(10) & _
        "for line in io.lines('lua548vb6_iotest.tmp') do t[#t+1] = line end" & Chr$(10) & _
        "os.remove('lua548vb6_iotest.tmp')" & Chr$(10) & _
        "return #t, t[1], t[3]", 3), ""
    CheckL "iolib: io.lines count", lua_tointegerx(L, 1, 0), 3
    Check "iolib: io.lines first", (CStringA(lua_tostring(L, 2)) = "a"), ""
    Check "iolib: io.lines last", (CStringA(lua_tostring(L, 3)) = "c"), ""
    lua_settop L, 0

    Check "iolib: exec f:lines", ExecBase(L, _
        "local f = assert(io.open('lua548vb6_iotest.tmp', 'w'))" & Chr$(10) & _
        "f:write('x\ny\n')" & Chr$(10) & _
        "f:close()" & Chr$(10) & _
        "local g = assert(io.open('lua548vb6_iotest.tmp', 'r'))" & Chr$(10) & _
        "local n = 0" & Chr$(10) & _
        "for line in g:lines() do n = n + 1 end" & Chr$(10) & _
        "g:close()" & Chr$(10) & _
        "os.remove('lua548vb6_iotest.tmp')" & Chr$(10) & _
        "return n", 1), ""
    CheckL "iolib: f:lines count", lua_tointegerx(L, 1, 0), 2
    lua_settop L, 0

    Check "iolib: exec setvbuf/flush", ExecBase(L, _
        "local f = io.tmpfile()" & Chr$(10) & _
        "local a = f:setvbuf('no')" & Chr$(10) & _
        "local b = f:setvbuf('full', 1024)" & Chr$(10) & _
        "f:write('x')" & Chr$(10) & _
        "local c = f:flush()" & Chr$(10) & _
        "f:close()" & Chr$(10) & _
        "return a, b, c", 3), ""
    CheckL "iolib: setvbuf no", lua_toboolean(L, 1), 1
    CheckL "iolib: setvbuf full", lua_toboolean(L, 2), 1
    CheckL "iolib: flush", lua_toboolean(L, 3), 1
    lua_settop L, 0

    Check "iolib: exec default input", ExecBase(L, _
        "local f = assert(io.open('lua548vb6_iotest.tmp', 'w'))" & Chr$(10) & _
        "f:write('q\n')" & Chr$(10) & _
        "f:close()" & Chr$(10) & _
        "local old = io.input()" & Chr$(10) & _
        "local g = io.input('lua548vb6_iotest.tmp')" & Chr$(10) & _
        "local line = io.read('l')" & Chr$(10) & _
        "io.input():close()" & Chr$(10) & _
        "io.input(old)" & Chr$(10) & _
        "os.remove('lua548vb6_iotest.tmp')" & Chr$(10) & _
        "return line", 1), ""
    Check "iolib: default input line", (CStringA(lua_tostring(L, 1)) = "q"), _
        CStringA(lua_tostring(L, 1))
    lua_settop L, 0

    Check "iolib: exec invalid mode", ExecBase(L, _
        "local ok = pcall(io.open, 'x', 'z') return ok", 1), ""
    CheckL "iolib: invalid mode fails", lua_toboolean(L, 1), 0
    lua_settop L, 0

    Check "iolib: exec invalid format", ExecBase(L, _
        "local f = io.tmpfile()" & Chr$(10) & _
        "local ok = pcall(function() return f:read('z') end)" & Chr$(10) & _
        "f:close()" & Chr$(10) & _
        "return ok", 1), ""
    CheckL "iolib: invalid format fails", lua_toboolean(L, 1), 0
    lua_settop L, 0

    Check "iolib: exec popen type", ExecBase(L, _
        "return type(io.popen), type(io.tmpfile)", 2), ""
    Check "iolib: popen is function", (CStringA(lua_tostring(L, 1)) = "function"), ""
    Check "iolib: tmpfile is function", (CStringA(lua_tostring(L, 2)) = "function"), ""
    lua_settop L, 0

    lua_close L
End Sub

Private Sub TestUtf8Lib()
    Dim L As Long
    Dim nm As Long

    L = luaL_newstate()
    Check "utf8lib: state", (L <> 0), ""
    If L = 0 Then Exit Sub
    luaopen_base L
    lua_settop L, 0
    luaopen_string L
    nm = AllocCStringA("string")
    lua_setglobal L, nm
    MemFree nm
    lua_settop L, 0
    luaopen_utf8 L
    nm = AllocCStringA("utf8")
    lua_setglobal L, nm
    MemFree nm
    lua_settop L, 0

    Check "utf8lib: exec len", ExecBase(L, _
        "return utf8.len('hello'), utf8.len('h\xC3\xA9llo'), utf8.len('abc',2,-1)", 3), ""
    CheckL "utf8lib: len ascii", lua_tointegerx(L, 1, 0), 5
    CheckL "utf8lib: len utf8", lua_tointegerx(L, 2, 0), 5
    CheckL "utf8lib: len range", lua_tointegerx(L, 3, 0), 2
    lua_settop L, 0

    Check "utf8lib: exec len invalid", ExecBase(L, _
        "local n, p = utf8.len('\xFF') return n, p", 2), ""
    CheckL "utf8lib: invalid is nil", lua_type(L, 1), LUA_TNIL
    CheckL "utf8lib: invalid position", lua_tointegerx(L, 2, 0), 1
    lua_settop L, 0

    Check "utf8lib: exec surrogate strict/lax", ExecBase(L, _
        "local a = utf8.len('\xED\xA0\x80')" & Chr$(10) & _
        "local b = utf8.len('\xED\xA0\x80',1,-1,true)" & Chr$(10) & _
        "return a, b", 2), ""
    CheckL "utf8lib: strict surrogate nil", lua_type(L, 1), LUA_TNIL
    CheckL "utf8lib: lax surrogate length", lua_tointegerx(L, 2, 0), 1
    lua_settop L, 0

    Check "utf8lib: exec codepoint", ExecBase(L, _
        "return utf8.codepoint('A\xC3\xA9'), utf8.codepoint('\xC3\xA9z',1,2)", 2), ""
    CheckL "utf8lib: codepoint ascii", lua_tointegerx(L, 1, 0), 65
    CheckL "utf8lib: codepoint utf8", lua_tointegerx(L, 2, 0), 233
    lua_settop L, 0

    Check "utf8lib: exec codepoint lax", ExecBase(L, _
        "return utf8.codepoint('\xED\xA0\x80',1,-1,true)", 1), ""
    CheckL "utf8lib: codepoint surrogate", lua_tointegerx(L, 1, 0), 55296
    lua_settop L, 0

    Check "utf8lib: exec char", ExecBase(L, _
        "local s = utf8.char(65,233)" & Chr$(10) & _
        "return #s, string.byte(s,1), string.byte(s,2), string.byte(s,3), #utf8.char(233)", 5), ""
    CheckL "utf8lib: char length", lua_tointegerx(L, 1, 0), 3
    CheckL "utf8lib: char ascii byte", lua_tointegerx(L, 2, 0), 65
    CheckL "utf8lib: char utf8 byte 1", lua_tointegerx(L, 3, 0), 195
    CheckL "utf8lib: char utf8 byte 2", lua_tointegerx(L, 4, 0), 169
    CheckL "utf8lib: char single length", lua_tointegerx(L, 5, 0), 2
    lua_settop L, 0

    Check "utf8lib: exec offset", ExecBase(L, _
        "local s = 'A\xC3\xA9B'" & Chr$(10) & _
        "return utf8.offset(s,1), utf8.offset(s,2), utf8.offset(s,3)," & Chr$(10) & _
        "utf8.offset(s,4), utf8.offset(s,-1), utf8.offset(s,-2)," & Chr$(10) & _
        "utf8.offset(s,0,3), utf8.offset(s,5)", 8), ""
    CheckL "utf8lib: offset 1", lua_tointegerx(L, 1, 0), 1
    CheckL "utf8lib: offset 2", lua_tointegerx(L, 2, 0), 2
    CheckL "utf8lib: offset 3", lua_tointegerx(L, 3, 0), 4
    CheckL "utf8lib: offset 4", lua_tointegerx(L, 4, 0), 5
    CheckL "utf8lib: offset -1", lua_tointegerx(L, 5, 0), 4
    CheckL "utf8lib: offset -2", lua_tointegerx(L, 6, 0), 2
    CheckL "utf8lib: offset zero", lua_tointegerx(L, 7, 0), 2
    CheckL "utf8lib: offset missing", lua_type(L, 8), LUA_TNIL
    lua_settop L, 0

    Check "utf8lib: exec offset continuation", ExecBase(L, _
        "local s = 'A\xC3\xA9B'" & Chr$(10) & _
        "return pcall(utf8.offset, s, 1, 3)", 1), ""
    CheckL "utf8lib: continuation fails", lua_toboolean(L, 1), 0
    lua_settop L, 0

    Check "utf8lib: exec codes", ExecBase(L, _
        "local p1,c1,p2,c2" & Chr$(10) & _
        "for p,c in utf8.codes('A\xC3\xA9') do" & Chr$(10) & _
        "  if p == 1 then p1,c1 = p,c else p2,c2 = p,c end" & Chr$(10) & _
        "end" & Chr$(10) & _
        "return p1,c1,p2,c2", 4), ""
    CheckL "utf8lib: codes first pos", lua_tointegerx(L, 1, 0), 1
    CheckL "utf8lib: codes first code", lua_tointegerx(L, 2, 0), 65
    CheckL "utf8lib: codes second pos", lua_tointegerx(L, 3, 0), 2
    CheckL "utf8lib: codes second code", lua_tointegerx(L, 4, 0), 233
    lua_settop L, 0

    Check "utf8lib: exec codes lax", ExecBase(L, _
        "local n, last = 0, nil" & Chr$(10) & _
        "for p,c in utf8.codes('\xED\xA0\x80', true) do n=n+1 last=c end" & Chr$(10) & _
        "return n, last", 2), ""
    CheckL "utf8lib: lax codes count", lua_tointegerx(L, 1, 0), 1
    CheckL "utf8lib: lax codes value", lua_tointegerx(L, 2, 0), 55296
    lua_settop L, 0

    Check "utf8lib: exec codes strict", ExecBase(L, _
        "return pcall(function()" & Chr$(10) & _
        "  for p,c in utf8.codes('\xED\xA0\x80') do end" & Chr$(10) & _
        "end)", 1), ""
    CheckL "utf8lib: strict codes fails", lua_toboolean(L, 1), 0
    lua_settop L, 0

    Check "utf8lib: exec charpattern", ExecBase(L, _
        "local s = utf8.charpattern" & Chr$(10) & _
        "return type(s), #s, string.byte(s,1), string.byte(s,2)", 4), ""
    Check "utf8lib: charpattern type", (CStringA(lua_tostring(L, 1)) = "string"), ""
    CheckL "utf8lib: charpattern length", lua_tointegerx(L, 2, 0), 14
    CheckL "utf8lib: charpattern first", lua_tointegerx(L, 3, 0), 91
    CheckL "utf8lib: charpattern nul", lua_tointegerx(L, 4, 0), 0
    lua_settop L, 0

    Check "utf8lib: exec range char", ExecBase(L, _
        "return pcall(utf8.char, 0x80000000)", 1), ""
    CheckL "utf8lib: char out of range", lua_toboolean(L, 1), 0
    lua_settop L, 0

    Check "utf8lib: exec range char neg", ExecBase(L, _
        "return pcall(utf8.char, -1)", 1), ""
    CheckL "utf8lib: char neg out of range", lua_toboolean(L, 1), 0
    lua_settop L, 0

    Check "utf8lib: exec range codepoint", ExecBase(L, _
        "return pcall(utf8.codepoint, '\xFF')", 1), ""
    CheckL "utf8lib: codepoint invalid", lua_toboolean(L, 1), 0
    lua_settop L, 0

    Check "utf8lib: exec range len", ExecBase(L, _
        "return pcall(utf8.len, 'abc', 0)", 1), ""
    CheckL "utf8lib: len out of bounds", lua_toboolean(L, 1), 0
    lua_settop L, 0

    lua_close L
End Sub

Private Sub TestLoadLib()
    Dim L As Long
    Dim nm As Long
    Dim fnum As Integer
    Dim dir As String
    Dim luaDir As String
    Dim luaPath As String
    Dim dllPath As String

    dir = App.Path
    luaDir = Replace(dir, "\", "/")
    luaPath = luaDir & "/?.lua"
    dllPath = luaDir & "/no_such_module_xyz.dll"

    ' Two Lua modules on disk for the file searcher and searchpath tests.
    fnum = FreeFile
    Open dir & "\ldtest_mod.lua" For Output As #fnum
    Print #fnum, "return {v=42}"
    Close #fnum
    fnum = FreeFile
    Open dir & "\ldfile_mod.lua" For Output As #fnum
    Print #fnum, "return {v=7}"
    Close #fnum

    L = luaL_newstate()
    Check "loadlib: state", (L <> 0), ""
    If L = 0 Then Exit Sub
    luaopen_base L
    lua_settop L, 0
    luaopen_string L
    nm = AllocCStringA("string")
    lua_setglobal L, nm
    MemFree nm
    lua_settop L, 0
    luaopen_package L
    nm = AllocCStringA("package")
    lua_setglobal L, nm
    MemFree nm
    lua_settop L, 0

    '--- package table shape --------------------------------------------------
    Check "loadlib: exec shape", ExecBase(L, _
        "return type(package), type(package.config), type(package.path)," & Chr$(10) & _
        "type(package.cpath), type(package.searchers), type(package.preload)," & Chr$(10) & _
        "type(package.loaded), #package.searchers", 8), ""
    Check "loadlib: package type", (CStringA(lua_tostring(L, 1)) = "table"), ""
    Check "loadlib: config type", (CStringA(lua_tostring(L, 2)) = "string"), ""
    Check "loadlib: path type", (CStringA(lua_tostring(L, 3)) = "string"), ""
    Check "loadlib: cpath type", (CStringA(lua_tostring(L, 4)) = "string"), ""
    Check "loadlib: searchers type", (CStringA(lua_tostring(L, 5)) = "table"), ""
    Check "loadlib: preload type", (CStringA(lua_tostring(L, 6)) = "table"), ""
    Check "loadlib: loaded type", (CStringA(lua_tostring(L, 7)) = "table"), ""
    CheckL "loadlib: searcher count", lua_tointegerx(L, 8, 0), 4
    lua_settop L, 0

    Check "loadlib: exec config", ExecBase(L, _
        "return string.byte(package.config,1)," & Chr$(10) & _
        "string.find(package.config, '\n', 1, true) ~= nil", 2), ""
    CheckL "loadlib: config dirsep", lua_tointegerx(L, 1, 0), 92
    CheckL "loadlib: config newline", lua_toboolean(L, 2), 1
    lua_settop L, 0

    Check "loadlib: exec searcher types", ExecBase(L, _
        "return type(package.searchers[1]), type(package.searchers[2])," & Chr$(10) & _
        "type(package.searchers[3]), type(package.searchers[4])", 4), ""
    Check "loadlib: searcher1 fn", (CStringA(lua_tostring(L, 1)) = "function"), ""
    Check "loadlib: searcher2 fn", (CStringA(lua_tostring(L, 2)) = "function"), ""
    Check "loadlib: searcher3 fn", (CStringA(lua_tostring(L, 3)) = "function"), ""
    Check "loadlib: searcher4 fn", (CStringA(lua_tostring(L, 4)) = "function"), ""
    lua_settop L, 0

    '--- require via package.preload -----------------------------------------
    Check "loadlib: exec preload", ExecBase(L, _
        "package.preload['ldpre'] = function(name, data) return {name=name, data=data} end" & Chr$(10) & _
        "local m, d = require('ldpre')" & Chr$(10) & _
        "local m2, d2 = require('ldpre')" & Chr$(10) & _
        "return m.name, d, (m == m2), (package.loaded['ldpre'] == m)", 4), ""
    Check "loadlib: preload name", (CStringA(lua_tostring(L, 1)) = "ldpre"), ""
    Check "loadlib: preload data", (CStringA(lua_tostring(L, 2)) = ":preload:"), ""
    CheckL "loadlib: preload cached", lua_toboolean(L, 3), 1
    CheckL "loadlib: preload loaded", lua_toboolean(L, 4), 1
    lua_settop L, 0

    Check "loadlib: exec nil module", ExecBase(L, _
        "package.preload['ldnil'] = function() return nil end" & Chr$(10) & _
        "local m = require('ldnil')" & Chr$(10) & _
        "return m, package.loaded['ldnil']", 2), ""
    CheckL "loadlib: nil module true", lua_toboolean(L, 1), 1
    CheckL "loadlib: nil module loaded", lua_toboolean(L, 2), 1
    lua_settop L, 0

    Check "loadlib: exec missing", ExecBase(L, _
        "local ok, err = pcall(require, 'surely_missing_module_xyz')" & Chr$(10) & _
        "return ok, type(err), (string.find(err, 'not found') ~= nil)", 3), ""
    CheckL "loadlib: missing fails", lua_toboolean(L, 1), 0
    Check "loadlib: missing err type", (CStringA(lua_tostring(L, 2)) = "string"), ""
    CheckL "loadlib: missing message", lua_toboolean(L, 3), 1
    lua_settop L, 0

    '--- searchpath -----------------------------------------------------------
    Check "loadlib: exec searchpath", ExecBase(L, _
        "local f = package.searchpath('ldtest_mod', " & Chr$(34) & luaPath & Chr$(34) & ")" & Chr$(10) & _
        "local g, err = package.searchpath('nope_xyz', " & Chr$(34) & luaPath & Chr$(34) & ")" & Chr$(10) & _
        "return f, g, type(err), (string.find(err, 'no file') ~= nil)", 4), ""
    Check "loadlib: searchpath found", (CStringA(lua_tostring(L, 1)) = luaDir & "/ldtest_mod.lua"), ""
    CheckL "loadlib: searchpath missing nil", lua_isnil(L, 2), 1
    Check "loadlib: searchpath err type", (CStringA(lua_tostring(L, 3)) = "string"), ""
    CheckL "loadlib: searchpath no file", lua_toboolean(L, 4), 1
    lua_settop L, 0

    '--- searcher_Lua / luaL_loadfile ----------------------------------------
    Check "loadlib: exec file module", ExecBase(L, _
        "package.path = " & Chr$(34) & luaPath & Chr$(34) & Chr$(10) & _
        "local m = require('ldfile_mod')" & Chr$(10) & _
        "return m.v, (package.loaded['ldfile_mod'] == m)", 2), ""
    CheckL "loadlib: file module value", lua_tointegerx(L, 1, 0), 7
    CheckL "loadlib: file module loaded", lua_toboolean(L, 2), 1
    lua_settop L, 0

    '--- package.loadlib on a missing DLL ------------------------------------
    Check "loadlib: exec loadlib missing", ExecBase(L, _
        "local f, err, where = package.loadlib(" & Chr$(34) & dllPath & Chr$(34) & ", 'luaopen_x')" & Chr$(10) & _
        "return f, type(err), where", 3), ""
    CheckL "loadlib: loadlib fail nil", lua_isnil(L, 1), 1
    Check "loadlib: loadlib err type", (CStringA(lua_tostring(L, 2)) = "string"), ""
    Check "loadlib: loadlib where", (CStringA(lua_tostring(L, 3)) = "open"), ""
    lua_settop L, 0

    lua_close L

    On Error Resume Next
    Kill dir & "\ldtest_mod.lua"
    Kill dir & "\ldfile_mod.lua"
    On Error GoTo 0
End Sub

Private Sub TestDbLib()
    Dim L As Long
    Dim nm As Long
    Dim ud As Long

    L = luaL_newstate()
    Check "dblib: state", (L <> 0), ""
    If L = 0 Then Exit Sub
    luaopen_base L
    lua_settop L, 0
    luaopen_string L
    nm = AllocCStringA("string")
    lua_setglobal L, nm
    MemFree nm
    lua_settop L, 0
    luaopen_debug L
    nm = AllocCStringA("debug")
    lua_setglobal L, nm
    MemFree nm
    lua_settop L, 0

    ' a userdata with one user value (io files have none)
    ud = lua_newuserdatauv(L, 8, 1)
    nm = AllocCStringA("ud")
    lua_setglobal L, nm
    MemFree nm
    lua_settop L, 0

    Check "dblib: exec shape", ExecBase(L, _
        "return type(debug), type(debug.getinfo), type(debug.sethook)," & Chr$(10) & _
        "type(debug.traceback), type(debug.getlocal), type(debug.upvaluejoin)", 6), ""
    Check "dblib: debug type", (CStringA(lua_tostring(L, 1)) = "table"), ""
    Check "dblib: getinfo fn", (CStringA(lua_tostring(L, 2)) = "function"), ""
    Check "dblib: sethook fn", (CStringA(lua_tostring(L, 3)) = "function"), ""
    Check "dblib: traceback fn", (CStringA(lua_tostring(L, 4)) = "function"), ""
    Check "dblib: getlocal fn", (CStringA(lua_tostring(L, 5)) = "function"), ""
    Check "dblib: upvaluejoin fn", (CStringA(lua_tostring(L, 6)) = "function"), ""
    lua_settop L, 0

    '--- registry / metatable -------------------------------------------------
    Check "dblib: exec registry", ExecBase(L, _
        "local r = debug.getregistry()" & Chr$(10) & _
        "return type(r), type(r[2])", 2), ""
    Check "dblib: registry type", (CStringA(lua_tostring(L, 1)) = "table"), ""
    Check "dblib: registry loaded", (CStringA(lua_tostring(L, 2)) = "table"), ""
    lua_settop L, 0

    Check "dblib: exec metatable", ExecBase(L, _
        "local t = {}" & Chr$(10) & _
        "local mt = {__index = function() return 99 end}" & Chr$(10) & _
        "local r = debug.setmetatable(t, mt)" & Chr$(10) & _
        "return type(debug.getmetatable(t)), (r == t), t.x", 3), ""
    Check "dblib: getmetatable type", (CStringA(lua_tostring(L, 1)) = "table"), ""
    CheckL "dblib: setmetatable returns obj", lua_toboolean(L, 2), 1
    CheckL "dblib: setmetatable applied", lua_tointegerx(L, 3, 0), 99
    lua_settop L, 0

    Check "dblib: exec setmetatable error", ExecBase(L, _
        "return pcall(debug.setmetatable, {}, 5)", 1), ""
    CheckL "dblib: setmetatable rejects number", lua_toboolean(L, 1), 0
    lua_settop L, 0

    '--- getinfo --------------------------------------------------------------
    Check "dblib: exec getinfo", ExecBase(L, _
        "local function f(a, b) return a + b end" & Chr$(10) & _
        "local i = debug.getinfo(f, 'Snu')" & Chr$(10) & _
        "return i.what, i.nparams, i.isvararg, (i.linedefined > 0)," & Chr$(10) & _
        "type(i.source), type(i.short_src)", 6), ""
    Check "dblib: info what", (CStringA(lua_tostring(L, 1)) = "Lua"), ""
    CheckL "dblib: info nparams", lua_tointegerx(L, 2, 0), 2
    CheckL "dblib: info isvararg", lua_toboolean(L, 3), 0
    CheckL "dblib: info linedefined", lua_toboolean(L, 4), 1
    Check "dblib: info source type", (CStringA(lua_tostring(L, 5)) = "string"), ""
    Check "dblib: info short_src type", (CStringA(lua_tostring(L, 6)) = "string"), ""
    lua_settop L, 0

    Check "dblib: exec getinfo C", ExecBase(L, _
        "local i = debug.getinfo(print, 'S')" & Chr$(10) & _
        "return i.what, i.linedefined", 2), ""
    Check "dblib: info C what", (CStringA(lua_tostring(L, 1)) = "C"), ""
    CheckL "dblib: info C linedefined", lua_tointegerx(L, 2, 0), -1
    lua_settop L, 0

    Check "dblib: exec getinfo level", ExecBase(L, _
        "local i = debug.getinfo(1, 'l')" & Chr$(10) & _
        "return (i.currentline > 0)", 1), ""
    CheckL "dblib: info currentline", lua_toboolean(L, 1), 1
    lua_settop L, 0

    Check "dblib: exec getinfo fL", ExecBase(L, _
        "local function f() end" & Chr$(10) & _
        "local i = debug.getinfo(f, 'fL')" & Chr$(10) & _
        "return type(i.func), type(i.activelines)", 2), ""
    Check "dblib: info func", (CStringA(lua_tostring(L, 1)) = "function"), ""
    Check "dblib: info activelines", (CStringA(lua_tostring(L, 2)) = "table"), ""
    lua_settop L, 0

    '--- locals ---------------------------------------------------------------
    Check "dblib: exec local", ExecBase(L, _
        "local x = 10" & Chr$(10) & _
        "local n, v = debug.getlocal(1, 1)" & Chr$(10) & _
        "debug.setlocal(1, 1, 99)" & Chr$(10) & _
        "return n, v, x", 3), ""
    Check "dblib: local name", (CStringA(lua_tostring(L, 1)) = "x"), ""
    CheckL "dblib: local value", lua_tointegerx(L, 2, 0), 10
    CheckL "dblib: setlocal value", lua_tointegerx(L, 3, 0), 99
    lua_settop L, 0

    Check "dblib: exec local param", ExecBase(L, _
        "local function f(a, b) end" & Chr$(10) & _
        "return debug.getlocal(f, 1)", 1), ""
    Check "dblib: local param name", (CStringA(lua_tostring(L, 1)) = "a"), ""
    lua_settop L, 0

    '--- upvalues -------------------------------------------------------------
    Check "dblib: exec upvalue", ExecBase(L, _
        "local y = 5" & Chr$(10) & _
        "local function g() return y end" & Chr$(10) & _
        "local n, v = debug.getupvalue(g, 1)" & Chr$(10) & _
        "debug.setupvalue(g, 1, 7)" & Chr$(10) & _
        "return n, v, g()", 3), ""
    Check "dblib: upvalue name", (CStringA(lua_tostring(L, 1)) = "y"), ""
    CheckL "dblib: upvalue value", lua_tointegerx(L, 2, 0), 5
    CheckL "dblib: setupvalue value", lua_tointegerx(L, 3, 0), 7
    lua_settop L, 0

    Check "dblib: exec upvaluejoin", ExecBase(L, _
        "local a, b = 1, 2" & Chr$(10) & _
        "local f = function() return a end" & Chr$(10) & _
        "local h = function() return b end" & Chr$(10) & _
        "local id1 = debug.upvalueid(f, 1)" & Chr$(10) & _
        "local id2 = debug.upvalueid(h, 1)" & Chr$(10) & _
        "debug.upvaluejoin(f, 1, h, 1)" & Chr$(10) & _
        "return type(id1), (id1 ~= id2), f()", 3), ""
    Check "dblib: upvalueid type", (CStringA(lua_tostring(L, 1)) = "userdata"), ""
    CheckL "dblib: upvalueid distinct", lua_toboolean(L, 2), 1
    CheckL "dblib: upvaluejoin result", lua_tointegerx(L, 3, 0), 2
    lua_settop L, 0

    '--- traceback ------------------------------------------------------------
    Check "dblib: exec traceback", ExecBase(L, _
        "local tb = debug.traceback('boom', 1)" & Chr$(10) & _
        "return type(tb), (string.find(tb, 'stack traceback:', 1, true) ~= nil)," & Chr$(10) & _
        "(string.find(tb, 'boom', 1, true) ~= nil)", 3), ""
    Check "dblib: traceback type", (CStringA(lua_tostring(L, 1)) = "string"), ""
    CheckL "dblib: traceback header", lua_toboolean(L, 2), 1
    CheckL "dblib: traceback message", lua_toboolean(L, 3), 1
    lua_settop L, 0

    Check "dblib: exec traceback passthrough", ExecBase(L, _
        "local t = {}" & Chr$(10) & _
        "return debug.traceback(t) == t", 1), ""
    CheckL "dblib: traceback passthrough", lua_toboolean(L, 1), 1
    lua_settop L, 0

    '--- hooks ----------------------------------------------------------------
    Check "dblib: exec hooks", ExecBase(L, _
        "debug.sethook(function() end, 'crl', 7)" & Chr$(10) & _
        "local h, m, c = debug.gethook()" & Chr$(10) & _
        "debug.sethook()" & Chr$(10) & _
        "return type(h), m, c, debug.gethook()", 4), ""
    Check "dblib: hook function type", (CStringA(lua_tostring(L, 1)) = "function"), ""
    Check "dblib: hook mask", (CStringA(lua_tostring(L, 2)) = "crl"), ""
    CheckL "dblib: hook count", lua_tointegerx(L, 3, 0), 7
    CheckL "dblib: hook cleared", lua_isnil(L, 4), 1
    lua_settop L, 0

    '--- user values ----------------------------------------------------------
    Check "dblib: exec uservalue", ExecBase(L, _
        "local r = debug.setuservalue(ud, 'uv')" & Chr$(10) & _
        "local v, ok = debug.getuservalue(ud)" & Chr$(10) & _
        "return type(r), v, ok", 3), ""
    Check "dblib: setuservalue returns ud", (CStringA(lua_tostring(L, 1)) = "userdata"), ""
    Check "dblib: uservalue value", (CStringA(lua_tostring(L, 2)) = "uv"), ""
    CheckL "dblib: uservalue present", lua_toboolean(L, 3), 1
    lua_settop L, 0

    Check "dblib: exec uservalue non-ud", ExecBase(L, _
        "return type(debug.getuservalue(123))", 1), ""
    Check "dblib: non-ud is nil", (CStringA(lua_tostring(L, 1)) = "nil"), ""
    lua_settop L, 0

    '--- setcstacklimit -------------------------------------------------------
    Check "dblib: exec cstacklimit", ExecBase(L, _
        "return type(debug.setcstacklimit(100)), (debug.setcstacklimit(100) > 0)", 2), ""
    Check "dblib: cstacklimit type", (CStringA(lua_tostring(L, 1)) = "number"), ""
    CheckL "dblib: cstacklimit positive", lua_toboolean(L, 2), 1
    lua_settop L, 0

    lua_close L
End Sub

Private Sub TestHooks()
    Dim L As Long

    L = luaL_newstate()
    Check "hooks: state", (L <> 0), ""
    If L = 0 Then Exit Sub
    luaL_openlibs L

    '--- count hook -----------------------------------------------------------
    Check "hooks: exec count", ExecBase(L, _
        "local n = 0" & Chr$(10) & _
        "debug.sethook(function() n = n + 1 end, '', 1)" & Chr$(10) & _
        "local s = 0" & Chr$(10) & _
        "for i = 1, 20 do s = s + i end" & Chr$(10) & _
        "debug.sethook()" & Chr$(10) & _
        "return n, s", 2), ""
    Check "hooks: count fired", (lua_tointegerx(L, 1, 0) > 0), ""
    CheckL "hooks: count sum", lua_tointegerx(L, 2, 0), 210
    lua_settop L, 0

    '--- line hook ------------------------------------------------------------
    Check "hooks: exec line", ExecBase(L, _
        "local seen = {}" & Chr$(10) & _
        "local n = 0" & Chr$(10) & _
        "debug.sethook(function(ev, line) n = n + 1; seen[line] = true end, 'l')" & Chr$(10) & _
        "local a = 1" & Chr$(10) & _
        "local b = a + 1" & Chr$(10) & _
        "debug.sethook()" & Chr$(10) & _
        "return n, seen[4], seen[5], b", 4), ""
    Check "hooks: line fired", (lua_tointegerx(L, 1, 0) > 0), ""
    CheckL "hooks: line 4 seen", lua_toboolean(L, 2), 1
    CheckL "hooks: line 5 seen", lua_toboolean(L, 3), 1
    CheckL "hooks: line result", lua_tointegerx(L, 4, 0), 2
    lua_settop L, 0

    '--- call / return hooks --------------------------------------------------
    Check "hooks: exec callret", ExecBase(L, _
        "local calls, rets = 0, 0" & Chr$(10) & _
        "local function f(x) return x + 1 end" & Chr$(10) & _
        "debug.sethook(function(ev)" & Chr$(10) & _
        "  if ev == 'call' then calls = calls + 1" & Chr$(10) & _
        "  elseif ev == 'return' then rets = rets + 1 end" & Chr$(10) & _
        "end, 'cr')" & Chr$(10) & _
        "local r = f(1)" & Chr$(10) & _
        "debug.sethook()" & Chr$(10) & _
        "return calls, rets, r", 3), ""
    Check "hooks: call fired", (lua_tointegerx(L, 1, 0) > 0), ""
    Check "hooks: return fired", (lua_tointegerx(L, 2, 0) > 0), ""
    CheckL "hooks: callret result", lua_tointegerx(L, 3, 0), 2
    lua_settop L, 0

    '--- tail-call hook -------------------------------------------------------
    Check "hooks: exec tailcall", ExecBase(L, _
        "local tails = 0" & Chr$(10) & _
        "local function g() return 1 end" & Chr$(10) & _
        "local function f() return g() end" & Chr$(10) & _
        "debug.sethook(function(ev) if ev == 'tail call' then tails = tails + 1 end end, 'c')" & Chr$(10) & _
        "local r = f()" & Chr$(10) & _
        "debug.sethook()" & Chr$(10) & _
        "return tails, r", 2), ""
    Check "hooks: tail call fired", (lua_tointegerx(L, 1, 0) > 0), ""
    CheckL "hooks: tail call result", lua_tointegerx(L, 2, 0), 1
    lua_settop L, 0

    '--- source:line on runtime errors ---------------------------------------
    Check "hooks: exec runerror", ExecBase(L, _
        "local t = nil" & Chr$(10) & _
        "local ok, msg = pcall(function() return t.x end)" & Chr$(10) & _
        "return ok, msg", 2), ""
    CheckL "hooks: runerror pcall false", lua_toboolean(L, 1), 0
    Check "hooks: runerror location", _
        (InStr(1, CStringA(lua_tostring(L, 2)), ":2: attempt to index") > 0), _
        CStringA(lua_tostring(L, 2))
    lua_settop L, 0

    '--- source:line from luaL_where (C library argument error) --------------
    Check "hooks: exec argerror", ExecBase(L, _
        "local ok, msg = pcall(function() return string.rep(nil, 2) end)" & Chr$(10) & _
        "return ok, msg", 2), ""
    CheckL "hooks: argerror pcall false", lua_toboolean(L, 1), 0
    Check "hooks: argerror location", _
        (InStr(1, CStringA(lua_tostring(L, 2)), ":1: bad argument #1 to 'rep'") > 0), _
        CStringA(lua_tostring(L, 2))
    lua_settop L, 0

    '--- luaL_argerror names the function being called -----------------------
    ' require(nil) is reached directly from a Lua chunk, so luaL_where finds a
    ' source:line and getfuncname finds the global name "require".
    Check "hooks: exec require arg", ExecBase(L, _
        "local ok, msg = pcall(function() require(nil) end)" & Chr$(10) & _
        "return ok, msg", 2), ""
    CheckL "hooks: require arg pcall false", lua_toboolean(L, 1), 0
    Check "hooks: require arg message", _
        (InStr(1, CStringA(lua_tostring(L, 2)), _
               ":1: bad argument #1 to 'require' (string expected, got nil)") > 0), _
        CStringA(lua_tostring(L, 2))
    lua_settop L, 0

    ' require(nil) called from pcall: no Lua caller, so no source prefix but
    ' pushglobalfuncname still reports the name.
    Check "hooks: exec require pcall arg", ExecBase(L, _
        "local ok, msg = pcall(require, nil)" & Chr$(10) & _
        "return ok, msg", 2), ""
    Check "hooks: require pcall message", _
        (CStringA(lua_tostring(L, 2)) = _
            "bad argument #1 to 'require' (string expected, got nil)"), _
        CStringA(lua_tostring(L, 2))
    lua_settop L, 0
End Sub

Private Sub TestCoroLib()
    Dim L As Long
    Dim nm As Long

    L = luaL_newstate()
    Check "corolib: state", (L <> 0), ""
    If L = 0 Then Exit Sub
    luaopen_base L
    lua_settop L, 0
    luaopen_string L
    nm = AllocCStringA("string")
    lua_setglobal L, nm
    MemFree nm
    lua_settop L, 0
    luaopen_coroutine L
    nm = AllocCStringA("coroutine")
    lua_setglobal L, nm
    MemFree nm
    lua_settop L, 0

    Check "corolib: exec shape", ExecBase(L, _
        "return type(coroutine), type(coroutine.create), type(coroutine.resume)," & Chr$(10) & _
        "type(coroutine.yield), type(coroutine.wrap), type(coroutine.close)", 6), ""
    Check "corolib: table", (CStringA(lua_tostring(L, 1)) = "table"), ""
    Check "corolib: create fn", (CStringA(lua_tostring(L, 2)) = "function"), ""
    Check "corolib: resume fn", (CStringA(lua_tostring(L, 3)) = "function"), ""
    Check "corolib: yield fn", (CStringA(lua_tostring(L, 4)) = "function"), ""
    Check "corolib: wrap fn", (CStringA(lua_tostring(L, 5)) = "function"), ""
    Check "corolib: close fn", (CStringA(lua_tostring(L, 6)) = "function"), ""
    lua_settop L, 0

    '--- create / resume / yield / status ------------------------------------
    Check "corolib: exec basic", ExecBase(L, _
        "local co = coroutine.create(function(a, b)" & Chr$(10) & _
        "  local c = coroutine.yield(a + b)" & Chr$(10) & _
        "  return c * 2" & Chr$(10) & _
        "end)" & Chr$(10) & _
        "local ok1, v1 = coroutine.resume(co, 3, 4)" & Chr$(10) & _
        "local st1 = coroutine.status(co)" & Chr$(10) & _
        "local ok2, v2 = coroutine.resume(co, 10)" & Chr$(10) & _
        "local st2 = coroutine.status(co)" & Chr$(10) & _
        "local ok3, v3 = coroutine.resume(co)" & Chr$(10) & _
        "return ok1, v1, st1, ok2, v2, st2, ok3, v3", 8), ""
    CheckL "corolib: first ok", lua_toboolean(L, 1), 1
    CheckL "corolib: first value", lua_tointegerx(L, 2, 0), 7
    Check "corolib: status suspended", (CStringA(lua_tostring(L, 3)) = "suspended"), ""
    CheckL "corolib: second ok", lua_toboolean(L, 4), 1
    CheckL "corolib: second value", lua_tointegerx(L, 5, 0), 20
    Check "corolib: status dead", (CStringA(lua_tostring(L, 6)) = "dead"), ""
    CheckL "corolib: dead resume fails", lua_toboolean(L, 7), 0
    Check "corolib: dead message", _
        (InStr(1, CStringA(lua_tostring(L, 8)), "dead", vbTextCompare) > 0), ""
    lua_settop L, 0

    '--- running / isyieldable -----------------------------------------------
    Check "corolib: exec running", ExecBase(L, _
        "local co, ismain = coroutine.running()" & Chr$(10) & _
        "return type(co), ismain", 2), ""
    Check "corolib: running type", (CStringA(lua_tostring(L, 1)) = "thread"), ""
    CheckL "corolib: running is main", lua_toboolean(L, 2), 1
    lua_settop L, 0

    Check "corolib: exec isyieldable main", ExecBase(L, _
        "return coroutine.isyieldable()", 1), ""
    CheckL "corolib: main not yieldable", lua_toboolean(L, 1), 0
    lua_settop L, 0

    Check "corolib: exec isyieldable co", ExecBase(L, _
        "local co = coroutine.create(function() return coroutine.isyieldable() end)" & Chr$(10) & _
        "local ok, v = coroutine.resume(co)" & Chr$(10) & _
        "return ok, v", 2), ""
    CheckL "corolib: co resume ok", lua_toboolean(L, 1), 1
    CheckL "corolib: co yieldable", lua_toboolean(L, 2), 1
    lua_settop L, 0

    '--- wrap -----------------------------------------------------------------
    Check "corolib: exec wrap", ExecBase(L, _
        "local f = coroutine.wrap(function(a)" & Chr$(10) & _
        "  local b = coroutine.yield(a + 1)" & Chr$(10) & _
        "  return b + 1" & Chr$(10) & _
        "end)" & Chr$(10) & _
        "local x = f(10)" & Chr$(10) & _
        "local y = f(20)" & Chr$(10) & _
        "return x, y", 2), ""
    CheckL "corolib: wrap first", lua_tointegerx(L, 1, 0), 11
    CheckL "corolib: wrap second", lua_tointegerx(L, 2, 0), 21
    lua_settop L, 0

    '--- close ----------------------------------------------------------------
    Check "corolib: exec close", ExecBase(L, _
        "local co = coroutine.create(function() coroutine.yield() end)" & Chr$(10) & _
        "coroutine.resume(co)" & Chr$(10) & _
        "local ok = coroutine.close(co)" & Chr$(10) & _
        "return ok, coroutine.status(co)", 2), ""
    CheckL "corolib: close ok", lua_toboolean(L, 1), 1
    Check "corolib: close dead", (CStringA(lua_tostring(L, 2)) = "dead"), ""
    lua_settop L, 0

    '--- errors ---------------------------------------------------------------
    Check "corolib: exec error", ExecBase(L, _
        "local co = coroutine.create(function() error('boom') end)" & Chr$(10) & _
        "local ok, err = coroutine.resume(co)" & Chr$(10) & _
        "return ok, type(err), (string.find(err, 'boom', 1, true) ~= nil)," & Chr$(10) & _
        "coroutine.status(co)", 4), ""
    CheckL "corolib: error ok false", lua_toboolean(L, 1), 0
    Check "corolib: error type", (CStringA(lua_tostring(L, 2)) = "string"), ""
    CheckL "corolib: error message", lua_toboolean(L, 3), 1
    Check "corolib: error dead", (CStringA(lua_tostring(L, 4)) = "dead"), ""
    lua_settop L, 0

    Check "corolib: exec wrap error", ExecBase(L, _
        "local f = coroutine.wrap(function() error('wboom') end)" & Chr$(10) & _
        "local ok, err = pcall(f)" & Chr$(10) & _
        "return ok, (string.find(err, 'wboom', 1, true) ~= nil)", 2), ""
    CheckL "corolib: wrap error false", lua_toboolean(L, 1), 0
    CheckL "corolib: wrap error message", lua_toboolean(L, 2), 1
    lua_settop L, 0

    '--- yield across pcall ---------------------------------------------------
    Check "corolib: exec pcall yield", ExecBase(L, _
        "local co = coroutine.create(function()" & Chr$(10) & _
        "  local ok, v = pcall(function() return coroutine.yield(42) end)" & Chr$(10) & _
        "  return ok, v" & Chr$(10) & _
        "end)" & Chr$(10) & _
        "local ok, v = coroutine.resume(co)" & Chr$(10) & _
        "local ok2, a, b = coroutine.resume(co, 'back')" & Chr$(10) & _
        "return ok, v, ok2, a, b", 5), ""
    CheckL "corolib: pcall yield ok", lua_toboolean(L, 1), 1
    CheckL "corolib: pcall yielded value", lua_tointegerx(L, 2, 0), 42
    CheckL "corolib: pcall resume ok", lua_toboolean(L, 3), 1
    CheckL "corolib: pcall inner ok", lua_toboolean(L, 4), 1
    Check "corolib: pcall inner value", (CStringA(lua_tostring(L, 5)) = "back"), ""
    lua_settop L, 0

    '--- normal status --------------------------------------------------------
    Check "corolib: exec normal", ExecBase(L, _
        "local co2" & Chr$(10) & _
        "local co1 = coroutine.create(function()" & Chr$(10) & _
        "  local ok, v = coroutine.resume(co2)" & Chr$(10) & _
        "  return v" & Chr$(10) & _
        "end)" & Chr$(10) & _
        "co2 = coroutine.create(function()" & Chr$(10) & _
        "  coroutine.yield(coroutine.status(co1))" & Chr$(10) & _
        "end)" & Chr$(10) & _
        "local ok, v = coroutine.resume(co1)" & Chr$(10) & _
        "return ok, v", 2), ""
    CheckL "corolib: normal resume ok", lua_toboolean(L, 1), 1
    Check "corolib: normal status", (CStringA(lua_tostring(L, 2)) = "normal"), ""
    lua_settop L, 0

    lua_close L
End Sub

Private Sub TestInit()
    Dim L As Long

    L = luaL_newstate()
    Check "init: state", (L <> 0), ""
    If L = 0 Then Exit Sub
    luaL_openlibs L
    CheckL "init: stack empty", lua_gettop(L), 0

    Check "init: exec globals", ExecBase(L, _
        "return type(_G), type(package), type(coroutine), type(table)," & Chr$(10) & _
        "type(io), type(os), type(string), type(math), type(utf8), type(debug)", 10), ""
    Check "init: _G", (CStringA(lua_tostring(L, 1)) = "table"), ""
    Check "init: package", (CStringA(lua_tostring(L, 2)) = "table"), ""
    Check "init: coroutine", (CStringA(lua_tostring(L, 3)) = "table"), ""
    Check "init: table", (CStringA(lua_tostring(L, 4)) = "table"), ""
    Check "init: io", (CStringA(lua_tostring(L, 5)) = "table"), ""
    Check "init: os", (CStringA(lua_tostring(L, 6)) = "table"), ""
    Check "init: string", (CStringA(lua_tostring(L, 7)) = "table"), ""
    Check "init: math", (CStringA(lua_tostring(L, 8)) = "table"), ""
    Check "init: utf8", (CStringA(lua_tostring(L, 9)) = "table"), ""
    Check "init: debug", (CStringA(lua_tostring(L, 10)) = "table"), ""
    lua_settop L, 0

    Check "init: exec functionality", ExecBase(L, _
        "local t = table.pack(1, 2, 3)" & Chr$(10) & _
        "local co = coroutine.create(function() coroutine.yield(7) end)" & Chr$(10) & _
        "local ok, v = coroutine.resume(co)" & Chr$(10) & _
        "return t.n, math.floor(3.9), string.upper('ab'), utf8.len('h\195\169')," & Chr$(10) & _
        "ok, v, type(io.tmpfile), type(os.time()), type(debug.getinfo)", 9), ""
    CheckL "init: table.pack", lua_tointegerx(L, 1, 0), 3
    CheckL "init: math.floor", lua_tointegerx(L, 2, 0), 3
    Check "init: string.upper", (CStringA(lua_tostring(L, 3)) = "AB"), ""
    CheckL "init: utf8.len", lua_tointegerx(L, 4, 0), 2
    CheckL "init: coroutine ok", lua_toboolean(L, 5), 1
    CheckL "init: coroutine value", lua_tointegerx(L, 6, 0), 7
    Check "init: io.tmpfile", (CStringA(lua_tostring(L, 7)) = "function"), ""
    Check "init: os.time", (CStringA(lua_tostring(L, 8)) = "number"), ""
    Check "init: debug.getinfo", (CStringA(lua_tostring(L, 9)) = "function"), ""
    lua_settop L, 0

    lua_close L
End Sub

Private Sub TestGC()
    Dim L As Long
    Dim res As Long
    Dim before As Long
    Dim after As Long

    L = luaL_newstate()
    Check "gc: state", (L <> 0), ""
    If L = 0 Then Exit Sub
    luaL_openlibs L
    lua_settop L, 0

    '--- lua_gc control options ----------------------------------------------
    Check "gc: running by default", (lua_gc(L, LUA_GCISRUNNING) = 1), ""
    res = lua_gc(L, LUA_GCSETPAUSE, 200)
    Check "gc: setpause returns old", (res > 0), ""
    res = lua_gc(L, LUA_GCSETSTEPMUL, 200)
    Check "gc: setstepmul returns old", (res > 0), ""
    res = lua_gc(L, LUA_GCCOUNTB)
    Check "gc: countb range", (res >= 0 And res < 1024), ""
    before = lua_gc(L, LUA_GCCOUNT)
    Check "gc: count positive", (before > 0), ""
    lua_gc L, LUA_GCSTOP
    Check "gc: stop", (lua_gc(L, LUA_GCISRUNNING) = 0), ""
    lua_gc L, LUA_GCRESTART
    Check "gc: restart", (lua_gc(L, LUA_GCISRUNNING) = 1), ""
    lua_gc L, LUA_GCSTEP, 0
    lua_gc L, LUA_GCSTEP, 1024
    Check "gc: step accepted", True, ""

    '--- collect frees memory -------------------------------------------------
    Check "gc: exec alloc", ExecBase(L, _
        "local t = {}" & Chr$(10) & _
        "for i = 1, 3000 do t[i] = { i, tostring(i) } end" & Chr$(10) & _
        "return #t", 1), ""
    CheckL "gc: alloc len", lua_tointegerx(L, 1, 0), 3000
    lua_settop L, 0
    before = lua_gc(L, LUA_GCCOUNT)
    lua_gc L, LUA_GCCOLLECT
    after = lua_gc(L, LUA_GCCOUNT)
    Check "gc: collect frees memory", (after <= before), ""

    '--- weak values ----------------------------------------------------------
    Check "gc: exec weak values", ExecBase(L, _
        "local t = setmetatable({}, {__mode='v'})" & Chr$(10) & _
        "local v = {}" & Chr$(10) & _
        "t[1] = v" & Chr$(10) & _
        "local present = t[1] ~= nil" & Chr$(10) & _
        "v = nil" & Chr$(10) & _
        "collectgarbage('collect')" & Chr$(10) & _
        "local count = 0" & Chr$(10) & _
        "for _ in pairs(t) do count = count + 1 end" & Chr$(10) & _
        "return present, count", 2), ""
    CheckL "gc: weak value was present", lua_toboolean(L, 1), 1
    CheckL "gc: weak value cleared", lua_tointegerx(L, 2, 0), 0
    lua_settop L, 0

    '--- weak keys ------------------------------------------------------------
    Check "gc: exec weak keys", ExecBase(L, _
        "local t = setmetatable({}, {__mode='k'})" & Chr$(10) & _
        "local k = {}" & Chr$(10) & _
        "t[k] = 10" & Chr$(10) & _
        "local present = t[k] == 10" & Chr$(10) & _
        "k = nil" & Chr$(10) & _
        "collectgarbage('collect')" & Chr$(10) & _
        "local count = 0" & Chr$(10) & _
        "for _ in pairs(t) do count = count + 1 end" & Chr$(10) & _
        "return present, count", 2), ""
    CheckL "gc: weak key was present", lua_toboolean(L, 1), 1
    CheckL "gc: weak key cleared", lua_tointegerx(L, 2, 0), 0
    lua_settop L, 0

    '--- ephemerons -----------------------------------------------------------
    Check "gc: exec ephemeron", ExecBase(L, _
        "local t = setmetatable({}, {__mode='k'})" & Chr$(10) & _
        "local k = {}" & Chr$(10) & _
        "t[k] = k" & Chr$(10) & _
        "collectgarbage('collect')" & Chr$(10) & _
        "local kept = t[k] ~= nil" & Chr$(10) & _
        "k = nil" & Chr$(10) & _
        "collectgarbage('collect')" & Chr$(10) & _
        "local count = 0" & Chr$(10) & _
        "for _ in pairs(t) do count = count + 1 end" & Chr$(10) & _
        "return kept, count", 2), ""
    CheckL "gc: ephemeron kept live key", lua_toboolean(L, 1), 1
    CheckL "gc: ephemeron cleared dead key", lua_tointegerx(L, 2, 0), 0
    lua_settop L, 0

    '--- finalizers -----------------------------------------------------------
    Check "gc: exec finalizer", ExecBase(L, _
        "local log = {}" & Chr$(10) & _
        "do" & Chr$(10) & _
        "  local x = setmetatable({}, {__gc = function() log[#log+1] = 'fin' end})" & Chr$(10) & _
        "end" & Chr$(10) & _
        "collectgarbage('collect')" & Chr$(10) & _
        "return #log, log[1]", 2), ""
    CheckL "gc: finalizer ran once", lua_tointegerx(L, 1, 0), 1
    Check "gc: finalizer text", (CStringA(lua_tostring(L, 2)) = "fin"), ""
    lua_settop L, 0

    Check "gc: exec finalizer error", ExecBase(L, _
        "do" & Chr$(10) & _
        "  local x = setmetatable({}, {__gc = function() error('gc boom') end})" & Chr$(10) & _
        "end" & Chr$(10) & _
        "collectgarbage('collect')" & Chr$(10) & _
        "return 42", 1), ""
    CheckL "gc: finalizer error survived", lua_tointegerx(L, 1, 0), 42
    lua_settop L, 0

    '--- generational mode ----------------------------------------------------
    res = lua_gc(L, LUA_GCGEN, 0, 0)
    CheckL "gc: gen returns previous inc", res, LUA_GCINC
    Check "gc: exec gen churn", ExecBase(L, _
        "local keep" & Chr$(10) & _
        "for round = 1, 3 do" & Chr$(10) & _
        "  local t = {}" & Chr$(10) & _
        "  for i = 1, 1500 do t[i] = { i } end" & Chr$(10) & _
        "  keep = t[1]" & Chr$(10) & _
        "  t = nil" & Chr$(10) & _
        "  collectgarbage('collect')" & Chr$(10) & _
        "end" & Chr$(10) & _
        "return keep[1], type(collectgarbage('count'))", 2), ""
    CheckL "gc: gen kept value", lua_tointegerx(L, 1, 0), 1
    Check "gc: gen count type", (CStringA(lua_tostring(L, 2)) = "number"), ""
    lua_settop L, 0
    res = lua_gc(L, LUA_GCINC, 0, 0, 0)
    CheckL "gc: inc returns previous gen", res, LUA_GCGEN
    lua_gc L, LUA_GCCOLLECT

    '--- strings survive collection ------------------------------------------
    Check "gc: exec strings", ExecBase(L, _
        "local s = 'hello'" & Chr$(10) & _
        "collectgarbage('collect')" & Chr$(10) & _
        "return s == 'hello', #s, collectgarbage('isrunning')", 3), ""
    CheckL "gc: interned string intact", lua_toboolean(L, 1), 1
    CheckL "gc: string length intact", lua_tointegerx(L, 2, 0), 5
    CheckL "gc: isrunning from lua", lua_toboolean(L, 3), 1
    lua_settop L, 0

    lua_close L
End Sub

Private Sub TestTableLib()
    Dim L As Long
    Dim nm As Long

    L = luaL_newstate()
    Check "tablelib: state", (L <> 0), ""
    If L = 0 Then Exit Sub
    luaopen_table L
    nm = AllocCStringA("table")
    lua_setglobal L, nm
    MemFree nm
    lua_settop L, 0

    Check "tablelib: insert", ExecBase(L, _
        "local t={1,2}; table.insert(t,3); return #t", 1), ""
    CheckL "tablelib: insert len", lua_tointegerx(L, -1, 0), 3
    lua_settop L, 0

    Check "tablelib: insert pos", ExecBase(L, _
        "local t={1,2}; table.insert(t,1,0); return t[1],t[2],t[3]", 3), ""
    CheckL "tablelib: pos first", lua_tointegerx(L, 1, 0), 0
    CheckL "tablelib: pos second", lua_tointegerx(L, 2, 0), 1
    CheckL "tablelib: pos third", lua_tointegerx(L, 3, 0), 2
    lua_settop L, 0

    Check "tablelib: remove", ExecBase(L, _
        "local t={1,2,3}; local v=table.remove(t,1); return v, #t, t[1]", 3), ""
    CheckL "tablelib: remove value", lua_tointegerx(L, 1, 0), 1
    CheckL "tablelib: remove len", lua_tointegerx(L, 2, 0), 2
    CheckL "tablelib: remove shifted", lua_tointegerx(L, 3, 0), 2
    lua_settop L, 0

    Check "tablelib: concat", ExecBase(L, _
        "return table.concat({'a','b','c'}, '-')", 1), ""
    Check "tablelib: concat text", (CStringA(lua_tostring(L, -1)) = "a-b-c"), ""
    lua_settop L, 0

    Check "tablelib: pack", ExecBase(L, _
        "local t=table.pack(10,20,30); return t.n, t[2]", 2), ""
    CheckL "tablelib: pack n", lua_tointegerx(L, 1, 0), 3
    CheckL "tablelib: pack second", lua_tointegerx(L, 2, 0), 20
    lua_settop L, 0

    Check "tablelib: unpack", ExecBase(L, _
        "local t=table.pack(5,6); return table.unpack(t,1,2)", 2), ""
    CheckL "tablelib: unpack first", lua_tointegerx(L, 1, 0), 5
    CheckL "tablelib: unpack second", lua_tointegerx(L, 2, 0), 6
    lua_settop L, 0

    Check "tablelib: move", ExecBase(L, _
        "local t={1,2,3}; table.move(t,1,3,2); return t[2],t[3],t[4]", 3), ""
    CheckL "tablelib: move 2", lua_tointegerx(L, 1, 0), 1
    CheckL "tablelib: move 3", lua_tointegerx(L, 2, 0), 2
    CheckL "tablelib: move 4", lua_tointegerx(L, 3, 0), 3
    lua_settop L, 0

    Check "tablelib: sort", ExecBase(L, _
        "local t={3,1,2}; table.sort(t); return t[1],t[2],t[3]", 3), ""
    CheckL "tablelib: sort 1", lua_tointegerx(L, 1, 0), 1
    CheckL "tablelib: sort 2", lua_tointegerx(L, 2, 0), 2
    CheckL "tablelib: sort 3", lua_tointegerx(L, 3, 0), 3
    lua_settop L, 0

    Check "tablelib: sort desc", ExecBase(L, _
        "local t={3,1,2}; table.sort(t, function(a,b) return a>b end)" & Chr$(10) & _
        "return t[1],t[2],t[3]", 3), ""
    CheckL "tablelib: desc 1", lua_tointegerx(L, 1, 0), 3
    CheckL "tablelib: desc 2", lua_tointegerx(L, 2, 0), 2
    CheckL "tablelib: desc 3", lua_tointegerx(L, 3, 0), 1
    lua_settop L, 0

    lua_close L
End Sub

Private Sub TestCallbacks()
    Dim pfn As Long
    Dim res As Long

    pfn = FnPtr(AddressOf SelfTestDouble)
    Check "callback: AddressOf (1 arg)", (pfn <> 0), ""
    If pfn <> 0 Then
        res = StdCall1Int(pfn, 21)
        CheckL "callback: stdcall 1 arg", res, 42
    End If

    pfn = FnPtr(AddressOf SelfTestAdd)
    If pfn <> 0 Then
        res = StdCall2Int(pfn, 1000, 234)
        CheckL "callback: stdcall 2 args", res, 1234
    End If

    ' A LuaVariantArg result must carry the VT_I4 value.
    Dim va As LuaVariantArg
    pfn = FnPtr(AddressOf SelfTestDouble)
    If pfn <> 0 Then
        DispCall1 pfn, CC_STDCALL, VT_I4, 7, va
        CheckL "callback: DispCall1 result", ResultI4(va), 14
    End If

    ' Sanity check for the C ABI bridge: msvcrt's abs() is cdecl.
    Dim h As Long
    h = LoadLibraryA("msvcrt.dll")
    Check "callback: msvcrt loaded", (h <> 0), ""
    If h <> 0 Then
        Dim pfnAbs As Long
        pfnAbs = GetProcAddress(h, "abs")
        Check "callback: abs resolved", (pfnAbs <> 0), ""
        If pfnAbs <> 0 Then
            res = CDecl1Int(pfnAbs, -9)
            CheckL "callback: cdecl abs(-9)", res, 9
        End If
    End If
End Sub

'--- entry point -----------------------------------------------------------------

' Split a command line into arguments; double quotes group spaces and are removed.
Private Function SplitArgs(ByVal s As String) As String()
    Dim res() As String
    Dim n As Long
    Dim i As Long
    Dim ch As String
    Dim cur As String
    Dim inQuote As Boolean

    ReDim res(0 To 63)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch = """" Then
            inQuote = Not inQuote
        ElseIf ch = " " And Not inQuote Then
            If Len(cur) > 0 Then
                res(n) = cur
                n = n + 1
                cur = ""
            End If
        Else
            cur = cur & ch
        End If
    Next i
    If Len(cur) > 0 Then
        res(n) = cur
        n = n + 1
    End If
    If n = 0 Then
        ReDim res(0 To 0)
        res(0) = ""
        SplitArgs = res
    Else
        ReDim Preserve res(0 To n - 1)
        SplitArgs = res
    End If
End Function

Private Function LuaTopString(ByVal L As Long) As String
    Dim p As Long
    p = lua_tostring(L, -1)
    If p <> 0 Then LuaTopString = CStringA(p)
End Function

' Write m_dumpBuf[0..m_dumpLen) to a file as raw bytes.
Private Function WriteDumpFile(ByVal path As String, ByVal length As Long) As Boolean
    Dim f As Integer
    Dim buf() As Byte

    On Error GoTo failed
    f = FreeFile
    Open path For Binary As #f
    If length > 0 Then
        ReDim buf(0 To length - 1)
        MemCopy VarPtr(buf(0)), m_dumpBuf, length
        Put #f, , buf
    End If
    Close #f
    WriteDumpFile = True
    Exit Function
failed:
    On Error Resume Next
    If f <> 0 Then Close #f
End Function

'--- command line ---------------------------------------------------------------

' Write a raw byte string to a standard handle (stdout/stderr).
Private Sub CliWrite(ByVal which As Long, ByVal s As String)
    Dim p As Long
    Dim n As Long
    Dim wrote As Long
    Dim h As Long

    n = Len(s)
    If n = 0 Then Exit Sub
    p = AllocCStringBytes(s)
    h = GetStdHandle(which)
    If h = 0 Or h = -1 Then h = GetStdHandle(STD_OUTPUT_HANDLE)
    If h <> 0 And h <> -1 Then
        Call WriteFile(h, p, n, VarPtr(wrote), 0)
    End If
    MemFree p
End Sub

Private Sub CliOut(ByVal s As String)
    CliWrite STD_OUTPUT_HANDLE, s
End Sub

Private Sub CliErr(ByVal s As String)
    CliWrite STD_ERROR_HANDLE, s
End Sub

' Flush CRT streams, then terminate with an exit code (skips VB6 teardown).
Private Sub CliExit(ByVal code As Long)
    crt_fflush 0
    ExitProcess code
End Sub

' A VB6 Standard EXE is a GUI-subsystem process, so it has no console when it is
' launched from cmd.exe/PowerShell. Attach to the parent console (or create one)
' so the base library's print() reaches the terminal.
Private Sub EnsureConsole()
    Dim h As Long

    If AttachConsole(ATTACH_PARENT_PROCESS) <> 0 Then Exit Sub
    h = GetStdHandle(STD_OUTPUT_HANDLE)
    If h = 0 Or h = -1 Then
        Call AllocConsole
    End If
End Sub

Private Function IsConsoleHandle(ByVal h As Long) As Boolean
    Dim m As Long

    If h = 0 Or h = -1 Then Exit Function
    IsConsoleHandle = (GetConsoleMode(h, m) <> 0)
End Function

' Bind the CRT std streams to the console (only when stdout is a console), so
' io.write/io.read use the same device as print(). Redirected handles are left
' alone: msvcrt already bound them at process start.
Private Sub RebindStdStreams()
    Dim pIn As Long
    Dim pOut As Long
    Dim mR As Long
    Dim mW As Long

    pIn = AllocCStringA("CONIN$")
    pOut = AllocCStringA("CONOUT$")
    mR = AllocCStringA("r")
    mW = AllocCStringA("w")
    Call crt_freopen(pIn, mR, crt_stdstream(0))
    Call crt_freopen(pOut, mW, crt_stdstream(1))
    Call crt_freopen(pOut, mW, crt_stdstream(2))
    MemFree pIn
    MemFree pOut
    MemFree mR
    MemFree mW
End Sub

' Truncate a file without using a CRT fd: a VB6 `Open` here could take fd 1
' (msvcrt binds its std fds lazily), making later io.write calls write into the
' log instead of stdout.
Private Sub TruncateFile(ByVal path As String)
    Dim h As Long

    h = CreateFileA(path, GENERIC_WRITE, 0, 0, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, 0)
    If h <> 0 And h <> -1 Then Call CloseHandle(h)
End Sub

Private Sub Usage()
    CliOut "Lua 5.4.8 (VB6 port)" & vbLf
    CliOut "usage:" & vbLf
    CliOut "  Lua548VB6.exe run <script.lua> [args...]" & vbLf
    CliOut "  Lua548VB6.exe compile <script.lua> [output.luac]" & vbLf
    CliOut "  Lua548VB6.exe <script.lua> [output.luac]    (same as compile)" & vbLf
    CliOut "  Lua548VB6.exe                               (run self-test)" & vbLf
End Sub

Private Function DefaultLuacPath(ByVal inPath As String) As String
    Dim dot As Long
    Dim sep As Long

    dot = InStrRev(inPath, ".")
    sep = InStrRev(inPath, "\")
    If dot > sep Then
        DefaultLuacPath = Left$(inPath, dot - 1) & ".luac"
    Else
        DefaultLuacPath = inPath & ".luac"
    End If
End Function

' CLI: load a Lua source file and dump its bytecode.
Private Function CompileCommand(args() As String, ByVal first As Long) As Long
    Dim inPath As String
    Dim outPath As String
    Dim L As Long
    Dim status As Long
    Dim p As Long

    inPath = args(first)
    If UBound(args) >= first + 1 Then
        outPath = args(first + 1)
    Else
        outPath = DefaultLuacPath(inPath)
    End If

    L = luaL_newstate()
    If L = 0 Then
        CliErr "lua: cannot create state" & vbLf
        CompileCommand = CLI_ERROR
        Exit Function
    End If

    p = AllocCStringA(inPath)
    status = luaL_loadfilex(L, p, 0)
    MemFree p
    If status <> LUA_OK Then
        Say "LOAD ERROR " & CStr(status) & ": " & LuaTopString(L)
        CliErr "lua: " & LuaTopString(L) & vbLf
        CompileCommand = CLI_ERROR
        Exit Function
    End If

    m_dumpBuf = 0
    m_dumpLen = 0
    m_dumpCap = 0
    status = lua_dump(L, FnPtr(AddressOf SelfTestWriter), 0, 0)
    If status <> 0 Then
        Say "DUMP ERROR " & CStr(status)
        CliErr "lua: dump failed (" & CStr(status) & ")" & vbLf
        CompileCommand = CLI_ERROR
        Exit Function
    End If

    If WriteDumpFile(outPath, m_dumpLen) Then
        Say "OK bytes=" & CStr(m_dumpLen) & " out=" & outPath
        CliOut "compiled " & outPath & " (" & CStr(m_dumpLen) & " bytes)" & vbLf
        CompileCommand = CLI_OK
    Else
        Say "WRITE ERROR: " & outPath
        CliErr "lua: cannot write " & outPath & vbLf
        CompileCommand = CLI_ERROR
    End If
    ' The process exits right after this; skip lua_close so the CLI path does
    ' not depend on full state teardown.
End Function

' CLI: load a Lua source file, open the standard libraries, and run it.
Private Function RunCommand(args() As String, ByVal first As Long) As Long
    Dim L As Long
    Dim status As Long
    Dim p As Long
    Dim i As Long
    Dim last As Long
    Dim msg As String

    L = luaL_newstate()
    If L = 0 Then
        CliErr "lua: cannot create state" & vbLf
        RunCommand = CLI_ERROR
        Exit Function
    End If
    luaL_openlibs L

    ' Global 'arg' table: [0] = script, [1..] = extra args, [-1] = executable.
    last = UBound(args)
    lua_createtable L, last - first + 2, 0
    For i = first To last
        p = AllocCStringA(args(i))
        lua_pushstring L, p
        MemFree p
        lua_rawseti L, -2, i - first
    Next i
    p = AllocCStringA("Lua548VB6.exe")
    lua_pushstring L, p
    MemFree p
    lua_rawseti L, -2, -1
    p = AllocCStringA("arg")
    lua_setglobal L, p
    MemFree p

    p = AllocCStringA(args(first))
    status = luaL_loadfilex(L, p, 0)
    MemFree p
    If status <> LUA_OK Then
        Say "LOAD ERROR " & CStr(status) & ": " & LuaTopString(L)
        CliErr "lua: " & LuaTopString(L) & vbLf
        RunCommand = CLI_ERROR
        Exit Function
    End If

    status = lua_pcallk(L, 0, LUA_MULTRET, 0, 0, 0)
    If status <> LUA_OK Then
        msg = LuaTopString(L)
        If Len(msg) = 0 Then msg = "(error object is not a string)"
        Say "RUN ERROR " & CStr(status) & ": " & msg
        CliErr "lua: " & msg & vbLf
        RunCommand = CLI_ERROR
        Exit Function
    End If

    Say "RUN OK " & args(first)
    RunCommand = CLI_OK
End Function

' CLI entry point: select run/compile/legacy compile, then terminate.
Private Sub CliMain(ByVal cmd As String)
    Dim args() As String
    Dim argc As Long
    Dim mode As String
    Dim rc As Long

    On Error GoTo cliFatal

    m_pLog = App.Path & "\compile.log"
    TruncateFile m_pLog

    args = SplitArgs(cmd)
    argc = UBound(args) + 1
    If argc = 0 Then
        Usage
        CliExit CLI_ERROR
    End If

    mode = LCase$(args(0))
    Select Case mode
        Case "run", "-r", "--run"
            If argc < 2 Then
                Usage
                CliExit CLI_ERROR
            End If
            rc = RunCommand(args, 1)
        Case "compile", "-c", "--compile"
            If argc < 2 Then
                Usage
                CliExit CLI_ERROR
            End If
            rc = CompileCommand(args, 1)
        Case Else
            rc = CompileCommand(args, 0)          ' legacy positional form
    End Select
    CliExit rc

cliFatal:
    CliErr "lua: error " & CStr(Err.Number) & ": " & Err.Description & vbLf
    CliExit CLI_ERROR
End Sub

Private Sub CheckI64(ByVal name As String, ByVal got As Currency, ByVal want As Currency)
    If I64Eq(got, want) Then
        m_nPass = m_nPass + 1
        Say "PASS  " & name
    Else
        m_nFail = m_nFail + 1
        Say "FAIL  " & name & "  got=" & I64ToStr(got) & " want=" & I64ToStr(want)
    End If
End Sub

Private Sub TestInt64()
    Dim q As Currency
    Dim r As Currency
    Dim d As Double
    Dim ok As Boolean

    CheckI64 "i64: fromlong 42", I64FromLong(42), I64From(42, 0)
    CheckI64 "i64: fromlong -1", I64FromLong(-1), I64From(-1, -1)
    CheckI64 "i64: max+1 wraps", I64Add(I64Max(), I64One()), I64Min()
    CheckI64 "i64: min-1 wraps", I64Sub(I64Min(), I64One()), I64Max()
    CheckI64 "i64: neg min", I64Neg(I64Min()), I64Min()
    CheckI64 "i64: -1 * -1", I64Mul(I64MinusOne(), I64MinusOne()), I64One()
    CheckI64 "i64: 2^32 * 2", I64Mul(I64From(0, 1), I64FromLong(2)), I64From(0, 2)
    CheckI64 "i64: -1 * 2", I64Mul(I64MinusOne(), I64FromLong(2)), I64From(-2, -1)

    I64UDivMod I64Max(), I64FromLong(10), q, r
    CheckI64 "i64: max/10", q, I64From(&HCCCCCCCC, &HCCCCCCC)
    CheckI64 "i64: max%10", r, I64FromLong(7)

    I64DivMod I64FromLong(-7), I64FromLong(2), q, r
    CheckI64 "i64: -7/2 (trunc)", q, I64FromLong(-3)
    CheckI64 "i64: -7%2 (trunc)", r, I64FromLong(-1)
    I64DivMod I64Min(), I64MinusOne(), q, r
    CheckI64 "i64: min/-1", q, I64Min()
    CheckI64 "i64: min%-1", r, I64Zero()

    CheckI64 "i64: 1<<62", I64Shl(I64One(), 62), I64From(0, &H40000000)
    CheckI64 "i64: 1<<63", I64Shl(I64One(), 63), I64Min()
    CheckI64 "i64: -8>>1 logical", I64Shr(I64FromLong(-8), 1), I64From(&HFFFFFFFC, &H7FFFFFFF)
    CheckI64 "i64: -1>>63", I64Shr(I64MinusOne(), 63), I64One()
    CheckI64 "i64: -1 and 255", I64And(I64MinusOne(), I64FromLong(255)), I64FromLong(255)
    CheckI64 "i64: not 0", I64Not(I64Zero()), I64MinusOne()

    d = I64ToDouble(I64Zero())
    Check "i64: toDouble 0", (d = 0#), ""
    d = I64ToDouble(I64FromLong(42))
    Check "i64: toDouble 42", (d = 42#), ""
    d = I64ToDouble(I64From(1, &H200000))
    Check "i64: toDouble 2^53+1 rounds even", (d = 9007199254740992#), ""
    d = I64ToDouble(I64Max())
    Check "i64: toDouble max", (d = 9223372036854775808#), ""
    d = I64ToDouble(I64Min())
    Check "i64: toDouble min", (d = -9223372036854775808#), ""

    ok = False
    CheckI64 "i64: fromDouble 42", I64FromDouble(42#, ok), I64FromLong(42)
    Check "i64: fromDouble 42 ok", ok, ""
    ok = False
    CheckI64 "i64: fromDouble -1.9", I64FromDouble(-1.9, ok), I64FromLong(-1)
    ok = False
    CheckI64 "i64: fromDouble 2^53", I64FromDouble(9007199254740992#, ok), I64From(0, &H200000)
    ok = True
    I64FromDouble 9223372036854775808#, ok
    Check "i64: fromDouble 2^63 rejected", Not ok, ""
    ok = False
    CheckI64 "i64: fromDouble min", I64FromDouble(-9223372036854775808#, ok), I64Min()
    Check "i64: fromDouble min ok", ok, ""
    ok = True
    I64FromDouble 1E+30, ok
    Check "i64: fromDouble 1e30 rejected", Not ok, ""

    Check "i64: toStr max", (I64ToStr(I64Max()) = "9223372036854775807"), I64ToStr(I64Max())
    Check "i64: toStr min", (I64ToStr(I64Min()) = "-9223372036854775808"), I64ToStr(I64Min())
    Check "i64: toStr -42", (I64ToStr(I64FromLong(-42)) = "-42"), I64ToStr(I64FromLong(-42))
End Sub

Private Sub TestInt64Engine()
    Dim L As Long
    Dim nm As Long
    Dim isn As Long
    Dim l32 As Long

    L = luaL_newstate()
    Check "i64e: state", (L <> 0), ""
    If L = 0 Then Exit Sub
    luaopen_base L
    lua_settop L, 0
    luaopen_math L
    nm = AllocCStringA("math")
    lua_setglobal L, nm
    MemFree nm
    lua_settop L, 0
    luaopen_string L
    nm = AllocCStringA("string")
    lua_setglobal L, nm
    MemFree nm
    lua_settop L, 0

    '--- limits ---------------------------------------------------------------
    Check "i64e: exec limits", ExecBase(L, _
        "return math.maxinteger, math.mininteger", 2), ""
    CheckI64 "i64e: maxinteger", lua_tointegerx64(L, 1, 0), I64Max()
    CheckI64 "i64e: mininteger", lua_tointegerx64(L, 2, 0), I64Min()
    lua_settop L, 0

    '--- wrapping and special division ---------------------------------------
    Check "i64e: exec wrap", ExecBase(L, _
        "return math.maxinteger + 1, math.mininteger - 1, " & _
        "math.mininteger // -1, math.mininteger % -1", 4), ""
    CheckI64 "i64e: max+1", lua_tointegerx64(L, 1, 0), I64Min()
    CheckI64 "i64e: min-1", lua_tointegerx64(L, 2, 0), I64Max()
    CheckI64 "i64e: min//-1", lua_tointegerx64(L, 3, 0), I64Min()
    CheckI64 "i64e: min%-1", lua_tointegerx64(L, 4, 0), I64Zero()
    lua_settop L, 0

    '--- shifts ---------------------------------------------------------------
    Check "i64e: exec shifts", ExecBase(L, _
        "return 1 << 0, 1 << 31, 1 << 32, 1 << 62, 1 << 63, 1 << 64, " & _
        "1 << 65, 1 << -1, -1 >> 63, -8 >> 1", 10), ""
    CheckI64 "i64e: 1<<0", lua_tointegerx64(L, 1, 0), I64One()
    CheckI64 "i64e: 1<<31", lua_tointegerx64(L, 2, 0), I64From(&H80000000, 0)
    CheckI64 "i64e: 1<<32", lua_tointegerx64(L, 3, 0), I64From(0, 1)
    CheckI64 "i64e: 1<<62", lua_tointegerx64(L, 4, 0), I64From(0, &H40000000)
    CheckI64 "i64e: 1<<63", lua_tointegerx64(L, 5, 0), I64Min()
    CheckI64 "i64e: 1<<64", lua_tointegerx64(L, 6, 0), I64Zero()
    CheckI64 "i64e: 1<<65", lua_tointegerx64(L, 7, 0), I64Zero()
    CheckI64 "i64e: 1<<-1", lua_tointegerx64(L, 8, 0), I64Zero()
    CheckI64 "i64e: -1>>63", lua_tointegerx64(L, 9, 0), I64One()
    CheckI64 "i64e: -8>>1", lua_tointegerx64(L, 10, 0), I64From(&HFFFFFFFC, &H7FFFFFFF)
    lua_settop L, 0

    '--- mixed int/float comparisons at the 2^63 boundary --------------------
    Check "i64e: exec cmp", ExecBase(L, _
        "return math.maxinteger < 2^63, math.maxinteger <= 2^63, " & _
        "2^63 > math.maxinteger, math.mininteger > -2^63, " & _
        "math.mininteger < 2^63", 5), ""
    CheckL "i64e: max < 2^63", lua_toboolean(L, 1), 1
    CheckL "i64e: max <= 2^63", lua_toboolean(L, 2), 1
    CheckL "i64e: 2^63 > max", lua_toboolean(L, 3), 1
    CheckL "i64e: min > -2^63", lua_toboolean(L, 4), 0
    CheckL "i64e: min < 2^63", lua_toboolean(L, 5), 1
    lua_settop L, 0

    '--- parsing / formatting -------------------------------------------------
    Check "i64e: exec parse", ExecBase(L, _
        "return tonumber('9223372036854775807'), " & _
        "tostring(-9223372036854775807), " & _
        "string.format('%d', math.maxinteger), " & _
        "string.format('%x', math.mininteger), " & _
        "string.format('%q', math.mininteger)", 5), ""
    CheckI64 "i64e: tonumber max", lua_tointegerx64(L, 1, 0), I64Max()
    Check "i64e: tostring -max", (CStringA(lua_tostring(L, 2)) = "-9223372036854775807"), _
        CStringA(lua_tostring(L, 2))
    Check "i64e: format %d", (CStringA(lua_tostring(L, 3)) = "9223372036854775807"), _
        CStringA(lua_tostring(L, 3))
    Check "i64e: format %x", (CStringA(lua_tostring(L, 4)) = "8000000000000000"), _
        CStringA(lua_tostring(L, 4))
    Check "i64e: format %q", (CStringA(lua_tostring(L, 5)) = "0x8000000000000000"), _
        CStringA(lua_tostring(L, 5))
    lua_settop L, 0

    '--- table keys beyond 2^32 ----------------------------------------------
    Check "i64e: exec table keys", ExecBase(L, _
        "local t = {} t[4294967296] = 'a' t[4294967297] = 'b' " & _
        "t[-4294967296] = 'c' return t[4294967296], t[4294967297], " & _
        "t[-4294967296], #t", 4), ""
    Check "i64e: key 2^32", (CStringA(lua_tostring(L, 1)) = "a"), ""
    Check "i64e: key 2^32+1", (CStringA(lua_tostring(L, 2)) = "b"), ""
    Check "i64e: key -2^32", (CStringA(lua_tostring(L, 3)) = "c"), ""
    CheckL "i64e: table length", lua_tointegerx(L, 4, 0), 0
    lua_settop L, 0

    ' Regression: concat must not corrupt the key register of t[#t+1].
    Check "i64e: exec concat append", ExecBase(L, _
        "local a,b,c = 'x','y','z' " & _
        "local t = { 'first' } " & _
        "t[#t+1] = a..b..c " & _
        "return #t, t[1], t[2]", 3), ""
    CheckL "i64e: concat append len", lua_tointegerx(L, 1, 0), 2
    Check "i64e: concat append value", (CStringA(lua_tostring(L, 3)) = "xyz"), _
        CStringA(lua_tostring(L, 3))
    lua_settop L, 0

    '--- math.random ---------------------------------------------------------
    Check "i64e: exec random", ExecBase(L, _
        "math.randomseed(12,34) " & _
        "local a = math.random(0) " & _
        "local b = math.random(0x100000000, 0x100000010) " & _
        "local s1,s2 = math.randomseed(12,34) " & _
        "return a, b, s1, s2", 4), ""
    CheckI64 "i64e: random(0) full", lua_tointegerx64(L, 1, 0), _
        I64From(&H1E3F8933, &HF7DF7D7C)
    CheckI64 "i64e: random big range", lua_tointegerx64(L, 2, 0), I64From(6, 1)
    CheckI64 "i64e: randomseed n1", lua_tointegerx64(L, 3, 0), I64FromLong(12)
    CheckI64 "i64e: randomseed n2", lua_tointegerx64(L, 4, 0), I64FromLong(34)
    lua_settop L, 0

    '--- pack / unpack -------------------------------------------------------
    Check "i64e: exec pack", ExecBase(L, _
        "return #string.pack('j', math.maxinteger), " & _
        "string.unpack('j', string.pack('j', math.mininteger)), " & _
        "string.packsize('i8i16j')", 3), ""
    CheckL "i64e: pack j size", lua_tointegerx(L, 1, 0), 8
    CheckI64 "i64e: pack/unpack j", lua_tointegerx64(L, 2, 0), I64Min()
    CheckL "i64e: packsize", lua_tointegerx(L, 3, 0), 32
    lua_settop L, 0

    '--- explicit 64-bit API and strict 32-bit shim -------------------------
    lua_pushinteger64 L, I64Max()
    Check "i64e: isinteger", lua_isinteger(L, -1), ""
    CheckI64 "i64e: api tointegerx64", lua_tointegerx64(L, -1, 0), I64Max()
    isn = -1
    l32 = lua_tointegerx(L, -1, VarPtr(isn))
    CheckL "i64e: strict shim isnum", isn, 0
    CheckL "i64e: strict shim value", l32, 0
    lua_settop L, 0

    '--- 64-bit table API ----------------------------------------------------
    lua_newtable L
    nm = AllocCStringA("big64")
    lua_pushstring L, nm
    MemFree nm
    lua_seti64 L, -2, I64From(0, 1)                 ' t[2^32] = "big64"
    CheckL "i64e: geti64 type", lua_geti64(L, -1, I64From(0, 1)), LUA_TSTRING
    Check "i64e: geti64 value", (CStringA(lua_tostring(L, -1)) = "big64"), ""
    lua_pop L, 1
    lua_pushinteger64 L, I64From(0, 2)
    lua_rawseti64 L, -2, I64From(0, 1)              ' raw t[2^32] = 2^33
    CheckL "i64e: rawgeti64 type", lua_rawgeti64(L, -1, I64From(0, 1)), LUA_TNUMBER
    CheckI64 "i64e: rawgeti64 value", lua_tointegerx64(L, -1, 0), I64From(0, 2)
    lua_settop L, 0

    lua_close L
End Sub

Public Sub Main()
    On Error GoTo fatal

    ' Command-line modes:
    '   Lua548VB6.exe run <script.lua> [args...]
    '   Lua548VB6.exe compile <script.lua> [output.luac]
    '   Lua548VB6.exe <script.lua> [output.luac]      (legacy compile)
    If Len(Command$) > 0 Then
        EnsureConsole
        ConfInit
        CtypeInit
        If Not CrtInit() Then
            CliErr "lua: CrtInit failed" & vbLf
            CliExit CLI_ERROR
        End If
        If IsConsoleHandle(GetStdHandle(STD_OUTPUT_HANDLE)) Then RebindStdStreams
        CliMain Command$
        Exit Sub
    End If

    LogStart
    Say "Lua 5.4.8 -> VB6 port - foundation self-test"
    Say "date: " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
    Say ""

    ConfInit
    CtypeInit
    Check "crt: CrtInit", CrtInit(), "msvcrt.dll entry points resolved"

    TestHeap
    TestMemoryOps
    TestUnsigned
    TestLayout
    TestTValue
    TestNodeHelpers
    TestCRTStrings
    TestNumbers
    TestMath
    TestFormatting
    TestFileIO
    TestTime
    TestLuaMem
    TestZio
    TestCtype
    TestOpCodes
    TestObjectLib
    TestPushFmt
    TestLuaString
    TestFunc
    TestTable
    TestTM
    TestState
    TestDo
    TestVM
    TestApi
    TestCode
    TestLex
    TestParser
    TestExec
    TestLoad
    TestAuxlib
    TestBase
    TestMathLib
    TestStrLib
    TestOSLib
    TestIOLib
    TestUtf8Lib
    TestLoadLib
    TestDbLib
    TestHooks
    TestCoroLib
    TestInit
    TestGC
    TestTableLib
    TestInt64
    TestInt64Engine
    TestCallbacks

    Say ""
    Say "passed: " & m_nPass
    Say "failed: " & m_nFail
    If m_nFail = 0 Then
        Say "RESULT: OK"
    Else
        Say "RESULT: FAILED"
    End If
    Exit Sub
fatal:
    Say ""
    Say "ERROR " & CStr(Err.Number) & ": " & Err.Description
    Say "RESULT: FAILED"
End Sub
