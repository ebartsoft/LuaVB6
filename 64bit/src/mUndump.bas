Attribute VB_Name = "mUndump"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\lundump.c (335 lines)
' Header : lundump.h
' Role   : Bytecode loader/undumper
' Status : COMPLETE (verified by round-trip dump/load tests)
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'===============================================================================
Option Explicit

' LoadState: lua_State *L; ZIO *Z; const char *name
Private Const US_L As Long = 0
Private Const US_Z As Long = 4
Private Const US_NAME As Long = 8
Private Const US_SIZE As Long = 12

' lundump.c:40  static l_noret error (LoadState *S, const char *why)
Private Sub u_undumpError(ByVal S As Long, ByVal why As String)
    Dim L As Long
    L = MemGetLong(S + US_L)
    luaO_pushfstring2 L, "%s: bad binary format (%s)", _
                      CStringA(MemGetLong(S + US_NAME)), why
    luaD_throw L, LUA_ERRSYNTAX
End Sub

' lundump.c:52  static void u_loadBlock (LoadState *S, void *b, size_t size)
Private Sub u_loadBlock(ByVal S As Long, ByVal b As Long, ByVal sz As Long)
    If luaZ_read(MemGetLong(S + US_Z), b, sz) <> 0 Then
        u_undumpError S, "truncated chunk"
    End If
End Sub

' lundump.c:61  static lu_byte u_loadByte (LoadState *S)
Private Function u_loadByte(ByVal S As Long) As Long
    Dim b As Long
    b = zgetc(MemGetLong(S + US_Z))
    If b = EOZ Then u_undumpError S, "truncated chunk"
    u_loadByte = b And &HFF
End Function

' lundump.c:69  static size_t u_loadUnsigned (LoadState *S, size_t limit)
Private Function u_loadUnsigned(ByVal S As Long, ByVal limit As Long) As Long
    Dim x As Long
    Dim b As Long
    limit = U32Shr(limit, 7)
    x = 0
    Do
        b = u_loadByte(S)
        If U32Cmp(x, limit) >= 0 Then u_undumpError S, "integer overflow"
        x = U32Shl(x, 7) Or (b And &H7F)
    Loop While (b And &H80) = 0
    u_loadUnsigned = x
End Function

' lundump.c:83  static size_t u_loadSize (LoadState *S)
Private Function u_loadSize(ByVal S As Long) As Long
    u_loadSize = u_loadUnsigned(S, MAX_SIZET)
End Function

' lundump.c:88  static int u_loadInt (LoadState *S)
Private Function u_loadInt(ByVal S As Long) As Long
    u_loadInt = u_loadUnsigned(S, MAX_INT)
End Function

' lundump.c:93  static lua_Number u_loadNumber (LoadState *S)
Private Function u_loadNumber(ByVal S As Long) As Double
    Dim x As Double
    u_loadBlock S, VarPtr(x), 8
    u_loadNumber = x
End Function

' lundump.c:100  static lua_Integer u_u_loadInteger (LoadState *S)
Private Function u_u_loadInteger(ByVal S As Long) As Currency
    Dim x As Currency
    u_loadBlock S, VarPtr(x), 8
    u_u_loadInteger = x
End Function

' lundump.c:110  static TString *u_u_loadStringN (LoadState *S, Proto *p)
Private Function u_u_loadStringN(ByVal S As Long, ByVal p As Long) As Long
    Dim L As Long
    Dim ts As Long
    Dim sz As Long
    Dim buff(0 To LUAI_MAXSHORTLEN) As Byte

    L = MemGetLong(S + US_L)
    sz = u_loadSize(S)
    If sz = 0 Then
        u_u_loadStringN = 0
        Exit Function
    End If
    sz = sz - 1
    If sz <= LUAI_MAXSHORTLEN Then                   ' short string?
        u_loadBlock S, VarPtr(buff(0)), sz
        ts = luaS_newlstr(L, VarPtr(buff(0)), sz)
    Else                                             ' long string
        ts = luaS_createlngstrobj(L, sz)
        setsvalue2s L, MemGetLong(L + LS_TOP), ts
        luaD_inctop L
        u_loadBlock S, getlngstr(ts), sz
        MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) - SV_SIZE
    End If
    luaC_objbarrier L, p, ts
    u_u_loadStringN = ts
End Function

' lundump.c:136  static TString *u_loadString (LoadState *S, Proto *p)
Private Function u_loadString(ByVal S As Long, ByVal p As Long) As Long
    u_loadString = u_u_loadStringN(S, p)
    If u_loadString = 0 Then u_undumpError S, "bad format for constant string"
End Function

' lundump.c:144  static void u_loadCode (LoadState *S, Proto *f)
Private Sub u_loadCode(ByVal S As Long, ByVal f As Long)
    Dim n As Long
    Dim L As Long
    n = u_loadInt(S)
    L = MemGetLong(S + US_L)
    MemPutLong f + P_CODE, luaM_newvectorchecked(L, n, 4)
    MemPutLong f + P_SIZECODE, n
    u_loadBlock S, MemGetLong(f + P_CODE), n * 4
End Sub

' lundump.c:155  static void u_loadConstants (LoadState *S, Proto *f)
Private Sub u_loadConstants(ByVal S As Long, ByVal f As Long)
    Dim i As Long
    Dim n As Long
    Dim L As Long
    Dim o As Long
    Dim t As Long
    Dim xf As Double

    L = MemGetLong(S + US_L)
    n = u_loadInt(S)
    MemPutLong f + P_K, luaM_newvectorchecked(L, n, TV_SIZE)
    MemPutLong f + P_SIZEK, n
    For i = 0 To n - 1
        setnilvalue MemGetLong(f + P_K) + i * TV_SIZE
    Next i
    For i = 0 To n - 1
        o = MemGetLong(f + P_K) + i * TV_SIZE
        t = u_loadByte(S)
        Select Case t
            Case LUA_VNIL
                setnilvalue o
            Case LUA_VFALSE
                setbfvalue o
            Case LUA_VTRUE
                setbtvalue o
            Case LUA_VNUMFLT
                u_loadBlock S, VarPtr(xf), 8
                setfltvalue o, xf
            Case LUA_VNUMINT
                setivalue64 o, u_u_loadInteger(S)
            Case LUA_VSHRSTR, LUA_VLNGSTR
                setsvalue2n L, o, u_loadString(S, f)
            Case Else
                u_undumpError S, "bad constant tag"
        End Select
    Next i
End Sub

' lundump.c:191  static void u_loadProtos (LoadState *S, Proto *f)
Private Sub u_loadProtos(ByVal S As Long, ByVal f As Long)
    Dim i As Long
    Dim n As Long
    Dim L As Long
    Dim p As Long
    L = MemGetLong(S + US_L)
    n = u_loadInt(S)
    MemPutLong f + P_P, luaM_newvectorchecked(L, n, 4)
    MemPutLong f + P_SIZEP, n
    For i = 0 To n - 1
        MemPutLong MemGetLong(f + P_P) + i * 4, 0
    Next i
    For i = 0 To n - 1
        p = luaF_newproto(L)
        MemPutLong MemGetLong(f + P_P) + i * 4, p
        luaC_objbarrier L, f, p
        u_loadFunction S, p, MemGetLong(f + P_SOURCE)
    Next i
End Sub

' lundump.c:212  static void u_loadUpvalues (LoadState *S, Proto *f)
Private Sub u_loadUpvalues(ByVal S As Long, ByVal f As Long)
    Dim i As Long
    Dim n As Long
    Dim L As Long
    Dim uv As Long
    L = MemGetLong(S + US_L)
    n = u_loadInt(S)
    MemPutLong f + P_UPVALUES, luaM_newvectorchecked(L, n, UVD_SIZE)
    MemPutLong f + P_SIZEUPVALUES, n
    For i = 0 To n - 1
        MemPutLong MemGetLong(f + P_UPVALUES) + i * UVD_SIZE + UVD_NAME, 0
    Next i
    For i = 0 To n - 1
        uv = MemGetLong(f + P_UPVALUES) + i * UVD_SIZE
        MemPutByte uv + UVD_INSTACK, u_loadByte(S)
        MemPutByte uv + UVD_IDX, u_loadByte(S)
        MemPutByte uv + UVD_KIND, u_loadByte(S)
    Next i
End Sub

' lundump.c:227  static void u_loadDebug (LoadState *S, Proto *f)
Private Sub u_loadDebug(ByVal S As Long, ByVal f As Long)
    Dim i As Long
    Dim n As Long
    Dim L As Long
    Dim e As Long

    L = MemGetLong(S + US_L)
    n = u_loadInt(S)
    MemPutLong f + P_LINEINFO, luaM_newvectorchecked(L, n, 1)
    MemPutLong f + P_SIZELINEINFO, n
    u_loadBlock S, MemGetLong(f + P_LINEINFO), n

    n = u_loadInt(S)
    MemPutLong f + P_ABSLINEINFO, luaM_newvectorchecked(L, n, ALI_SIZE)
    MemPutLong f + P_SIZEAbslineinfo, n
    For i = 0 To n - 1
        e = MemGetLong(f + P_ABSLINEINFO) + i * ALI_SIZE
        MemPutLong e + ALI_PC, u_loadInt(S)
        MemPutLong e + ALI_LINE, u_loadInt(S)
    Next i

    n = u_loadInt(S)
    MemPutLong f + P_LOCVARS, luaM_newvectorchecked(L, n, LV_SIZE)
    MemPutLong f + P_SIZELOCVARS, n
    For i = 0 To n - 1
        MemPutLong MemGetLong(f + P_LOCVARS) + i * LV_SIZE + LV_VARNAME, 0
    Next i
    For i = 0 To n - 1
        e = MemGetLong(f + P_LOCVARS) + i * LV_SIZE
        MemPutLong e + LV_VARNAME, u_u_loadStringN(S, f)
        MemPutLong e + LV_STARTPC, u_loadInt(S)
        MemPutLong e + LV_ENDPC, u_loadInt(S)
    Next i

    n = u_loadInt(S)
    If n <> 0 Then n = MemGetLong(f + P_SIZEUPVALUES)
    For i = 0 To n - 1
        MemPutLong MemGetLong(f + P_UPVALUES) + i * UVD_SIZE + UVD_NAME, _
                   u_u_loadStringN(S, f)
    Next i
End Sub

' lundump.c:258  static void u_loadFunction (LoadState *S, Proto *f, TString *psource)
Private Sub u_loadFunction(ByVal S As Long, ByVal f As Long, ByVal psource As Long)
    MemPutLong f + P_SOURCE, u_u_loadStringN(S, f)
    If MemGetLong(f + P_SOURCE) = 0 Then MemPutLong f + P_SOURCE, psource
    MemPutLong f + P_LINEDEFINED, u_loadInt(S)
    MemPutLong f + P_LASTLINEDEFINED, u_loadInt(S)
    MemPutByte f + P_NUMPARAMS, u_loadByte(S)
    MemPutByte f + P_IS_VARARG, u_loadByte(S)
    MemPutByte f + P_MAXSTACKSIZE, u_loadByte(S)
    u_loadCode S, f
    u_loadConstants S, f
    u_loadUpvalues S, f
    u_loadProtos S, f
    u_loadDebug S, f
End Sub

' lundump.c:275  static void checkliteral (LoadState *S, const char *s,
'                                          const char *msg)
Private Sub u_checkliteral(ByVal S As Long, ByVal lit As Long, ByVal ln As Long, _
                           ByVal msg As String)
    Dim buf As Long
    buf = MemAlloc(ln)
    u_loadBlock S, buf, ln
    If Not MemEqual(buf, lit, ln) Then u_undumpError S, msg
    MemFree buf
End Sub

' lundump.c:284  static void fchecksize (LoadState *S, size_t size,
'                                          const char *tname)
Private Sub u_fchecksize(ByVal S As Long, ByVal sizeVal As Long, ByVal tname As String)
    If u_loadByte(S) <> sizeVal Then
        u_undumpError S, tname & " size mismatch"
    End If
End Sub

' lundump.c:292  static void u_checkHeader (LoadState *S)
Private Sub u_checkHeader(ByVal S As Long)
    Dim L As Long
    Dim sig As Long
    Dim data As Long
    L = MemGetLong(S + US_L)

    sig = AllocCStringA("Lua")
    u_checkliteral S, sig, 3, "not a binary chunk"
    MemFree sig
    If u_loadByte(S) <> &H54 Then u_undumpError S, "version mismatch"
    If u_loadByte(S) <> 0 Then u_undumpError S, "format mismatch"
    data = MemAlloc(6)
    MemPutByte data, &H19
    MemPutByte data + 1, &H93
    MemPutByte data + 2, 13
    MemPutByte data + 3, 10
    MemPutByte data + 4, 26
    MemPutByte data + 5, 10
    u_checkliteral S, data, 6, "corrupted chunk"
    MemFree data
    u_fchecksize S, 4, "Instruction"
    u_fchecksize S, 8, "lua_Integer"
    u_fchecksize S, 8, "lua_Number"
    If Not I64Eq(u_u_loadInteger(S), I64FromLong(&H5678)) Then u_undumpError S, "integer format mismatch"
    If u_loadNumber(S) <> 370.5 Then u_undumpError S, "float format mismatch"
End Sub

' lundump.c:313  LClosure *luaU_undump (lua_State *L, ZIO *Z, const char *name)
Public Function luaU_undump(ByVal L As Long, ByVal Z As Long, ByVal name As Long) As Long
    Dim S As Long
    Dim cl As Long
    Dim p As Long
    Dim nm As String
    Dim namePtr As Long

    S = MemAllocZero(US_SIZE)
    nm = CStringA(name)
    If Left$(nm, 1) = "@" Or Left$(nm, 1) = "=" Then
        nm = Mid$(nm, 2)
    ElseIf Left$(nm, 1) = Chr$(27) Then
        nm = "binary string"
    End If
    namePtr = AllocCStringA(nm)
    MemPutLong S + US_L, L
    MemPutLong S + US_Z, Z
    MemPutLong S + US_NAME, namePtr

    u_checkHeader S
    cl = luaF_newLclosure(L, u_loadByte(S))
    setclLvalue2s L, MemGetLong(L + LS_TOP), cl
    luaD_inctop L
    p = luaF_newproto(L)
    MemPutLong cl + LC_P, p
    luaC_objbarrier L, cl, p
    u_loadFunction S, p, 0

    luaU_undump = cl
    MemFree namePtr
    MemFree S
End Function
