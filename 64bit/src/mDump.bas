Attribute VB_Name = "mDump"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\ldump.c (230 lines)
' Header : lundump.h
' Role   : Bytecode dumper (string.dump / luac)
' Status : COMPLETE (verified by round-trip dump/load tests)
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'===============================================================================
Option Explicit

' DumpState: L, writer, data, strip, status
Private Const DS_L As Long = 0
Private Const DS_WRITER As Long = 4
Private Const DS_DATA As Long = 8
Private Const DS_STRIP As Long = 12
Private Const DS_STATUS As Long = 16
Private Const DS_SIZE As Long = 20

Private Const DIBS As Long = 5        ' (32 + 6) / 7 for a 32-bit size_t

' ldump.c:41  static void dumpBlock (DumpState *D, const void *b, size_t size)
Private Sub dumpBlock(ByVal D As Long, ByVal b As Long, ByVal sz As Long)
    If MemGetLong(D + DS_STATUS) = 0 And sz > 0 Then
        MemPutLong D + DS_STATUS, CallWriter(MemGetLong(D + DS_WRITER), _
                    MemGetLong(D + DS_L), b, sz, MemGetLong(D + DS_DATA))
    End If
End Sub

' ldump.c:53  static void dumpByte (DumpState *D, int y)
Private Sub dumpByte(ByVal D As Long, ByVal y As Long)
    Dim b(0 To 0) As Byte
    b(0) = y And &HFF
    dumpBlock D, VarPtr(b(0)), 1
End Sub

' ldump.c:65  static void dumpSize (DumpState *D, size_t x)
Private Sub dumpSize(ByVal D As Long, ByVal x As Long)
    Dim buff(0 To DIBS - 1) As Byte
    Dim n As Long
    Dim v As Long
    n = 0
    v = x
    Do
        n = n + 1
        buff(DIBS - n) = v And &H7F
        v = U32Shr(v, 7)
    Loop While v <> 0
    buff(DIBS - 1) = buff(DIBS - 1) Or &H80
    dumpBlock D, VarPtr(buff(0)) + DIBS - n, n
End Sub

' ldump.c:77  static void dumpInt (DumpState *D, int x)
Private Sub dumpInt(ByVal D As Long, ByVal x As Long)
    dumpSize D, x
End Sub

' ldump.c:82  static void dumpNumber (DumpState *D, lua_Number x)
Private Sub dumpNumber(ByVal D As Long, ByVal x As Double)
    dumpBlock D, VarPtr(x), 8
End Sub

' ldump.c:87  static void dumpInteger (DumpState *D, lua_Integer x)
Private Sub dumpInteger(ByVal D As Long, ByVal x As Currency)
    dumpBlock D, VarPtr(x), 8
End Sub

' ldump.c:92  static void dumpString (DumpState *D, const TString *s)
Private Sub dumpString(ByVal D As Long, ByVal s As Long)
    If s = 0 Then
        dumpSize D, 0
    Else
        dumpSize D, tsslen(s) + 1
        dumpBlock D, getstr(s), tsslen(s)
    End If
End Sub

' ldump.c:104  static void dumpCode (DumpState *D, const Proto *f)
Private Sub dumpCode(ByVal D As Long, ByVal f As Long)
    dumpInt D, MemGetLong(f + P_SIZECODE)
    dumpBlock D, MemGetLong(f + P_CODE), MemGetLong(f + P_SIZECODE) * 4
End Sub

' ldump.c:112  static void dumpConstants (DumpState *D, const Proto *f)
Private Sub dumpConstants(ByVal D As Long, ByVal f As Long)
    Dim i As Long
    Dim n As Long
    Dim o As Long
    Dim tt As Long
    n = MemGetLong(f + P_SIZEK)
    dumpInt D, n
    For i = 0 To n - 1
        o = MemGetLong(f + P_K) + i * TV_SIZE
        tt = ttypetag(o)
        dumpByte D, tt
        Select Case tt
            Case LUA_VNUMFLT
                dumpNumber D, fltvalue(o)
            Case LUA_VNUMINT
                dumpInteger D, ivalue64(o)
            Case LUA_VSHRSTR, LUA_VLNGSTR
                dumpString D, tsvalue(o)
            Case Else
                ' nil, false, true: tag alone
        End Select
    Next i
End Sub

' ldump.c:138  static void dumpProtos (DumpState *D, const Proto *f)
Private Sub dumpProtos(ByVal D As Long, ByVal f As Long)
    Dim i As Long
    Dim n As Long
    n = MemGetLong(f + P_SIZEP)
    dumpInt D, n
    For i = 0 To n - 1
        dumpFunction D, MemGetLong(MemGetLong(f + P_P) + i * 4), _
                     MemGetLong(f + P_SOURCE)
    Next i
End Sub

' ldump.c:147  static void dumpUpvalues (DumpState *D, const Proto *f)
Private Sub dumpUpvalues(ByVal D As Long, ByVal f As Long)
    Dim i As Long
    Dim n As Long
    Dim uv As Long
    n = MemGetLong(f + P_SIZEUPVALUES)
    dumpInt D, n
    For i = 0 To n - 1
        uv = MemGetLong(f + P_UPVALUES) + i * UVD_SIZE
        dumpByte D, MemGetByte(uv + UVD_INSTACK)
        dumpByte D, MemGetByte(uv + UVD_IDX)
        dumpByte D, MemGetByte(uv + UVD_KIND)
    Next i
End Sub

' ldump.c:158  static void dumpDebug (DumpState *D, const Proto *f)
Private Sub dumpDebug(ByVal D As Long, ByVal f As Long)
    Dim i As Long
    Dim n As Long
    Dim e As Long
    Dim strip As Long
    strip = MemGetLong(D + DS_STRIP)

    If strip <> 0 Then n = 0 Else n = MemGetLong(f + P_SIZELINEINFO)
    dumpInt D, n
    dumpBlock D, MemGetLong(f + P_LINEINFO), n

    If strip <> 0 Then n = 0 Else n = MemGetLong(f + P_SIZEAbslineinfo)
    dumpInt D, n
    For i = 0 To n - 1
        e = MemGetLong(f + P_ABSLINEINFO) + i * ALI_SIZE
        dumpInt D, MemGetLong(e + ALI_PC)
        dumpInt D, MemGetLong(e + ALI_LINE)
    Next i

    If strip <> 0 Then n = 0 Else n = MemGetLong(f + P_SIZELOCVARS)
    dumpInt D, n
    For i = 0 To n - 1
        e = MemGetLong(f + P_LOCVARS) + i * LV_SIZE
        dumpString D, MemGetLong(e + LV_VARNAME)
        dumpInt D, MemGetLong(e + LV_STARTPC)
        dumpInt D, MemGetLong(e + LV_ENDPC)
    Next i

    If strip <> 0 Then n = 0 Else n = MemGetLong(f + P_SIZEUPVALUES)
    dumpInt D, n
    For i = 0 To n - 1
        dumpString D, MemGetLong(MemGetLong(f + P_UPVALUES) + i * UVD_SIZE + _
                                 UVD_NAME)
    Next i
End Sub

' ldump.c:183  static void dumpFunction (DumpState *D, const Proto *f,
'                                         TString *psource)
Private Sub dumpFunction(ByVal D As Long, ByVal f As Long, ByVal psource As Long)
    If MemGetLong(D + DS_STRIP) <> 0 Or MemGetLong(f + P_SOURCE) = psource Then
        dumpString D, 0
    Else
        dumpString D, MemGetLong(f + P_SOURCE)
    End If
    dumpInt D, MemGetLong(f + P_LINEDEFINED)
    dumpInt D, MemGetLong(f + P_LASTLINEDEFINED)
    dumpByte D, MemGetByte(f + P_NUMPARAMS)
    dumpByte D, MemGetByte(f + P_IS_VARARG)
    dumpByte D, MemGetByte(f + P_MAXSTACKSIZE)
    dumpCode D, f
    dumpConstants D, f
    dumpUpvalues D, f
    dumpProtos D, f
    dumpDebug D, f
End Sub

' ldump.c:201  static void dumpHeader (DumpState *D)
Private Sub dumpHeader(ByVal D As Long)
    Dim sig As Long
    Dim data As Long
    sig = AllocCStringBytes(Chr$(27) & "Lua")
    dumpBlock D, sig, 4
    MemFree sig
    dumpByte D, &H54
    dumpByte D, 0
    ' LUAC_DATA = "\x19\x93\r\n\x1a\n". Write the bytes explicitly:
    ' Chr$(&H93) would go through the ANSI code page (CP1252 0x93 -> U+201C)
    ' and AllocCStringBytes would then store the low byte 0x1C.
    data = MemAlloc(6)
    MemPutByte data, &H19
    MemPutByte data + 1, &H93
    MemPutByte data + 2, 13
    MemPutByte data + 3, 10
    MemPutByte data + 4, 26
    MemPutByte data + 5, 10
    dumpBlock D, data, 6
    MemFree data
    dumpByte D, 4
    dumpByte D, 8
    dumpByte D, 8
    dumpInteger D, I64FromLong(&H5678)
    dumpNumber D, 370.5
End Sub

' ldump.c:217  int luaU_dump (lua_State *L, const Proto *f, lua_Writer w,
'                             void *data, int strip)
Public Function luaU_dump(ByVal L As Long, ByVal f As Long, ByVal w As Long, _
                          ByVal data As Long, ByVal strip As Long) As Long
    Dim D As Long
    D = MemAllocZero(DS_SIZE)
    MemPutLong D + DS_L, L
    MemPutLong D + DS_WRITER, w
    MemPutLong D + DS_DATA, data
    MemPutLong D + DS_STRIP, strip
    MemPutLong D + DS_STATUS, 0
    dumpHeader D
    dumpByte D, MemGetLong(f + P_SIZEUPVALUES)
    dumpFunction D, f, 0
    luaU_dump = MemGetLong(D + DS_STATUS)
    MemFree D
End Function
