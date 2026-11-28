Attribute VB_Name = "mTM"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\ltm.c (271 lines)
' Header : ltm.h
' Role   : Tag methods / metamethods
' Status : TRANSLATED (ltm.c 1:1)
'
' Function checklist (source line, C name):
'   [x]    38  luaT_init
'   [x]    60  luaT_gettm
'   [x]    71  luaT_gettmbyobj
'   [x]    91  luaT_objtypename
'   [x]   103  luaT_callTM          (needs luaD_call / luaD_callnoyield)
'   [x]   119  luaT_callTMres       (needs luaD_call / luaD_callnoyield)
'   [x]   137  callbinTM
'   [x]   148  luaT_trybinTM        (lookup part is ready; call part pending mDo)
'   [x]   167  luaT_tryconcatTM
'   [x]   175  luaT_trybinassocTM
'   [x]   184  luaT_trybiniTM
'   [x]   201  luaT_callorderTM
'   [x]   221  luaT_callorderiTM
'   [x]   238  luaT_adjustvarargs  (needs luaD_checkstack)
'   [x]   258  luaT_getvarargs
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'===============================================================================
Option Explicit

' ltm.c:28  static const char udatatypename[] = "userdata"
' ltm.c:30  luaT_typenames_[LUA_TOTALTYPES]
' The C array is data. VB6 cannot initialise it statically, so each entry is
' allocated once (as a NUL-terminated C string) by TnamesInit.
Private m_tnames(0 To LUA_TOTALTYPES - 1) As Long
Private m_tnamesReady As Boolean

Private Sub TnamesInit()
    If m_tnamesReady Then Exit Sub
    m_tnames(0) = AllocCStringA("no value")
    m_tnames(1) = AllocCStringA("nil")
    m_tnames(2) = AllocCStringA("boolean")
    m_tnames(3) = AllocCStringA("userdata")
    m_tnames(4) = AllocCStringA("number")
    m_tnames(5) = AllocCStringA("string")
    m_tnames(6) = AllocCStringA("table")
    m_tnames(7) = AllocCStringA("function")
    m_tnames(8) = AllocCStringA("userdata")
    m_tnames(9) = AllocCStringA("thread")
    m_tnames(10) = AllocCStringA("upvalue")
    m_tnames(11) = AllocCStringA("proto")
    m_tnamesReady = True
End Sub

' ltm.h:69  ttypename(x) = luaT_typenames_[(x) + 1]
' Returns the C string pointer (0 when out of range).
Public Function ttypename(ByVal x As Long) As Long
    If Not m_tnamesReady Then TnamesInit
    If x + 1 < 0 Or x + 1 >= LUA_TOTALTYPES Then
        ttypename = 0
    Else
        ttypename = m_tnames(x + 1)
    End If
End Function

' Direct access to luaT_typenames_[i] (used by luaL_typename and tests).
Public Function luaT_typenames_(ByVal i As Long) As Long
    If Not m_tnamesReady Then TnamesInit
    If i < 0 Or i >= LUA_TOTALTYPES Then
        luaT_typenames_ = 0
    Else
        luaT_typenames_ = m_tnames(i)
    End If
End Function

'--- tag-method names ----------------------------------------------------------

' ltm.c:38  void luaT_init (lua_State *L)
Public Sub luaT_init(ByVal L As Long)
    Dim evs(0 To TM_N - 1) As String
    Dim i As Long
    Dim p As Long
    Dim ts As Long
    Dim g As Long

    evs(0) = "__index"
    evs(1) = "__newindex"
    evs(2) = "__gc"
    evs(3) = "__mode"
    evs(4) = "__len"
    evs(5) = "__eq"
    evs(6) = "__add"
    evs(7) = "__sub"
    evs(8) = "__mul"
    evs(9) = "__mod"
    evs(10) = "__pow"
    evs(11) = "__div"
    evs(12) = "__idiv"
    evs(13) = "__band"
    evs(14) = "__bor"
    evs(15) = "__bxor"
    evs(16) = "__shl"
    evs(17) = "__shr"
    evs(18) = "__unm"
    evs(19) = "__bnot"
    evs(20) = "__lt"
    evs(21) = "__le"
    evs(22) = "__concat"
    evs(23) = "__call"
    evs(24) = "__close"

    g = G_(L)
    For i = 0 To TM_N - 1
        p = AllocCStringA(evs(i))
        ts = luaS_new(L, p)
        MemFree p
        MemPutLong g + GS_TMNAME + i * 4, ts
        luaC_fix L, ts                             ' never collect these names
    Next i
End Sub

'--- lookup --------------------------------------------------------------------

' ltm.c:60  const TValue *luaT_gettm (Table *events, TMS ev, TString *ename)
Public Function luaT_gettm(ByVal events As Long, ByVal ev As Long, ByVal ename As Long) As Long
    Dim tm As Long
    tm = luaH_getshortstr(events, ename)
    If ttisnil(tm) Then                            ' no tag method?
        MemPutByte events + TB_FLAGS, _
                   MemGetByte(events + TB_FLAGS) Or U32Shl(1, ev)  ' cache it
        luaT_gettm = 0
    Else
        luaT_gettm = tm
    End If
End Function

' ltm.h:64  gfasttm / fasttm: cached lookup used by the VM and luaV_finish*.
Public Function fasttm(ByVal L As Long, ByVal et As Long, ByVal ev As Long) As Long
    If et = 0 Then Exit Function
    If (MemGetByte(et + TB_FLAGS) And U32Shl(1, ev)) <> 0 Then Exit Function
    fasttm = luaT_gettm(et, ev, MemGetLong(G_(L) + GS_TMNAME + ev * 4))
End Function
' ltm.c:71  const TValue *luaT_gettmbyobj (lua_State *L, const TValue *o,
'                                          TMS ev)
Public Function luaT_gettmbyobj(ByVal L As Long, ByVal o As Long, ByVal ev As Long) As Long
    Dim mt As Long
    Dim g As Long

    Select Case ttype(o)
        Case LUA_TTABLE
            mt = MemGetLong(hvalue(o) + TB_METATABLE)
        Case LUA_TUSERDATA
            mt = MemGetLong(uvalue(o) + UD_METATABLE)
        Case Else
            g = G_(L)
            mt = MemGetLong(g + GS_MT + ttype(o) * 4)
    End Select

    g = G_(L)
    If mt <> 0 Then
        luaT_gettmbyobj = luaH_getshortstr(mt, MemGetLong(g + GS_TMNAME + ev * 4))
    Else
        luaT_gettmbyobj = g + GS_NILVALUE
    End If
End Function

' ltm.c:91  const char *luaT_objtypename (lua_State *L, const TValue *o)
Public Function luaT_objtypename(ByVal L As Long, ByVal o As Long) As Long
    Dim mt As Long
    Dim name As Long
    Dim p As Long
    Dim ts As Long

    mt = 0
    If ttistable(o) Then
        mt = MemGetLong(hvalue(o) + TB_METATABLE)
    ElseIf ttisfulluserdata(o) Then
        mt = MemGetLong(uvalue(o) + UD_METATABLE)
    End If

    If mt <> 0 Then
        p = AllocCStringA("__name")
        ts = luaS_new(L, p)
        MemFree p
        name = luaH_getshortstr(mt, ts)
        If ttisstring(name) Then                   ' is '__name' a string?
            luaT_objtypename = getstr(tsvalue(name))
            Exit Function
        End If
    End If
    luaT_objtypename = ttypename(ttype(o))         ' standard type name
End Function

'--- metamethod dispatch -------------------------------------------------------

' C's Protect macro starts with 'savestate', which sets L->top to ci->top
' before an operation that may call a metamethod. VB6 must do this explicitly:
' otherwise luaT_callTM* places the call frame at the (stale) L->top, possibly
' overwriting the operands. Skips C frames; OP_CONCAT manages top itself.
Public Sub protectTop(ByVal L As Long)
    Dim ci As Long
    ci = MemGetLong(L + LS_CI)
    If isLuacode(ci) Then
        MemPutLong L + LS_TOP, MemGetLong(ci + CI_TOP)
    End If
End Sub

' ltm.c:103  void luaT_callTM (lua_State *L, const TValue *f, const TValue *p1,
'                             const TValue *p2, const TValue *p3)
Public Sub luaT_callTM(ByVal L As Long, ByVal f As Long, ByVal p1 As Long, _
                       ByVal p2 As Long, ByVal p3 As Long)
    Dim func As Long
    protectTop L
    func = MemGetLong(L + LS_TOP)
    setobj2s L, func, f
    setobj2s L, func + SV_SIZE, p1
    setobj2s L, func + 2 * SV_SIZE, p2
    setobj2s L, func + 3 * SV_SIZE, p3
    MemPutLong L + LS_TOP, func + 4 * SV_SIZE
    If isLuacode(MemGetLong(L + LS_CI)) Then
        Call luaD_call(L, func, 0)
    Else
        Call luaD_callnoyield(L, func, 0)
    End If
End Sub

' ltm.c:119  void luaT_callTMres (lua_State *L, const TValue *f,
'                                 const TValue *p1, const TValue *p2, StkId res)
Public Sub luaT_callTMres(ByVal L As Long, ByVal f As Long, ByVal p1 As Long, _
                          ByVal p2 As Long, ByVal res As Long)
    Dim result As Long
    Dim func As Long

    result = res - MemGetLong(L + LS_STACK)
    func = MemGetLong(L + LS_TOP)
    setobj2s L, func, f
    setobj2s L, func + SV_SIZE, p1
    setobj2s L, func + 2 * SV_SIZE, p2
    MemPutLong L + LS_TOP, func + 3 * SV_SIZE
    If isLuacode(MemGetLong(L + LS_CI)) Then
        Call luaD_call(L, func, 1)
    Else
        Call luaD_callnoyield(L, func, 1)
    End If
    res = MemGetLong(L + LS_STACK) + result
    MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) - SV_SIZE
    setobjs2s L, res, MemGetLong(L + LS_TOP)
End Sub

' ltm.c:137  static int callbinTM (lua_State *L, const TValue *p1,
'                                  const TValue *p2, StkId res, TMS ev)
Private Function callbinTM(ByVal L As Long, ByVal p1 As Long, ByVal p2 As Long, _
                           ByVal res As Long, ByVal ev As Long) As Boolean
    Dim tm As Long
    tm = luaT_gettmbyobj(L, p1, ev)          ' try first operand
    If ttisnil(tm) Then tm = luaT_gettmbyobj(L, p2, ev)
    If ttisnil(tm) Then Exit Function
    luaT_callTMres L, tm, p1, p2, res
    callbinTM = True
End Function

' ltm.c:148  void luaT_trybinTM (lua_State *L, const TValue *p1,
'                                const TValue *p2, StkId res, TMS ev)
Public Sub luaT_trybinTM(ByVal L As Long, ByVal p1 As Long, ByVal p2 As Long, _
                         ByVal res As Long, ByVal ev As Long)
    Dim msg As Long

    protectTop L
    If Not callbinTM(L, p1, p2, res, ev) Then
        Select Case ev
            Case TM_BAND, TM_BOR, TM_BXOR, TM_SHL, TM_SHR, TM_BNOT
                If ttisnumber(p1) And ttisnumber(p2) Then
                    luaG_tointerror L, p1, p2
                Else
                    msg = AllocCStringA("perform bitwise operation on")
                    luaG_opinterror L, p1, p2, msg
                End If
            Case Else
                msg = AllocCStringA("perform arithmetic on")
                luaG_opinterror L, p1, p2, msg
        End Select
    End If
End Sub

' ltm.c:167  void luaT_tryconcatTM (lua_State *L)
Public Sub luaT_tryconcatTM(ByVal L As Long)
    Dim top As Long
    top = MemGetLong(L + LS_TOP)
    If Not callbinTM(L, top - 2 * SV_SIZE, top - SV_SIZE, top - 2 * SV_SIZE, TM_CONCAT) Then
        luaG_concaterror L, top - 2 * SV_SIZE, top - SV_SIZE
    End If
End Sub

' ltm.c:175  void luaT_trybinassocTM (lua_State *L, const TValue *p1,
'                                     const TValue *p2, int flip, StkId res,
'                                     TMS ev)
Public Sub luaT_trybinassocTM(ByVal L As Long, ByVal p1 As Long, ByVal p2 As Long, _
                              ByVal flip As Long, ByVal res As Long, ByVal ev As Long)
    If flip <> 0 Then
        luaT_trybinTM L, p2, p1, res, ev
    Else
        luaT_trybinTM L, p1, p2, res, ev
    End If
End Sub

' ltm.c:184  void luaT_trybiniTM (lua_State *L, const TValue *p1,
'                                 lua_Integer i2, int flip, StkId res, TMS ev)
Public Sub luaT_trybiniTM(ByVal L As Long, ByVal p1 As Long, ByVal i2 As Currency, _
                          ByVal flip As Long, ByVal res As Long, ByVal ev As Long)
    Dim aux(0 To TV_SIZE - 1) As Byte
    setivalue64 VarPtr(aux(0)), i2
    luaT_trybinassocTM L, p1, VarPtr(aux(0)), flip, res, ev
End Sub

' ltm.c:201  int luaT_callorderTM (lua_State *L, const TValue *p1,
'                                   const TValue *p2, TMS ev)
Public Function luaT_callorderTM(ByVal L As Long, ByVal p1 As Long, ByVal p2 As Long, _
                                 ByVal ev As Long) As Boolean
    Dim ci As Long

    protectTop L
    If callbinTM(L, p1, p2, MemGetLong(L + LS_TOP), ev) Then
        luaT_callorderTM = Not l_isfalse(s2v(MemGetLong(L + LS_TOP)))
        Exit Function
    End If
    If ev = TM_LE Then
        ' try '!(p2 < p1)' for '(p1 <= p2)'
        ci = MemGetLong(L + LS_CI)
        MemPutShort ci + CI_CALLSTATUS, MemGetUShort(ci + CI_CALLSTATUS) Or CIST_LEQ
        If callbinTM(L, p2, p1, MemGetLong(L + LS_TOP), TM_LT) Then
            MemPutShort ci + CI_CALLSTATUS, MemGetUShort(ci + CI_CALLSTATUS) Xor CIST_LEQ
            luaT_callorderTM = l_isfalse(s2v(MemGetLong(L + LS_TOP)))
            Exit Function
        End If
    End If
    luaG_ordererror L, p1, p2
End Function

' ltm.c:221  int luaT_callorderiTM (lua_State *L, const TValue *p1, int v2,
'                                    int flip, int isfloat, TMS ev)
Public Function luaT_callorderiTM(ByVal L As Long, ByVal p1 As Long, ByVal v2 As Long, _
                                  ByVal flip As Long, ByVal isfloat As Long, ByVal ev As Long) As Boolean
    Dim aux(0 To TV_SIZE - 1) As Byte
    Dim p2 As Long
    Dim a1 As Long

    If isfloat <> 0 Then
        setfltvalue VarPtr(aux(0)), CDbl(v2)
    Else
        setivalue VarPtr(aux(0)), v2
    End If
    a1 = p1
    If flip <> 0 Then
        p2 = p1
        a1 = VarPtr(aux(0))
    Else
        p2 = VarPtr(aux(0))
    End If
    luaT_callorderiTM = luaT_callorderTM(L, a1, p2, ev)
End Function

' ltm.c:238  void luaT_adjustvarargs (lua_State *L, int nfixparams,
'                                      CallInfo *ci, const Proto *p)
Public Sub luaT_adjustvarargs(ByVal L As Long, ByVal nfixparams As Long, _
                              ByVal ci As Long, ByVal p As Long)
    Dim i As Long
    Dim actual As Long
    Dim nextra As Long

    actual = ((MemGetLong(L + LS_TOP) - MemGetLong(ci + CI_FUNC)) \ SV_SIZE) - 1
    nextra = actual - nfixparams
    MemPutLong ci + CI_U_L_NEXTRARGS, nextra
    luaD_checkstack L, MemGetByte(p + P_MAXSTACKSIZE) + 1

    ' copy function to the top of the stack
    setobjs2s L, MemGetLong(L + LS_TOP), MemGetLong(ci + CI_FUNC)
    MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) + SV_SIZE
    ' move fixed parameters to the top of the stack
    For i = 1 To nfixparams
        setobjs2s L, MemGetLong(L + LS_TOP), MemGetLong(ci + CI_FUNC) + i * SV_SIZE
        MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) + SV_SIZE
        setnilvalue MemGetLong(ci + CI_FUNC) + i * SV_SIZE
    Next i
    MemPutLong ci + CI_FUNC, MemGetLong(ci + CI_FUNC) + (actual + 1) * SV_SIZE
    MemPutLong ci + CI_TOP, MemGetLong(ci + CI_TOP) + (actual + 1) * SV_SIZE
End Sub

' ltm.c:258  void luaT_getvarargs (lua_State *L, CallInfo *ci, StkId where,
'                                    int wanted)
Public Sub luaT_getvarargs(ByVal L As Long, ByVal ci As Long, ByVal where As Long, ByVal wanted As Long)
    Dim i As Long
    Dim nextra As Long
    Dim w As Long

    nextra = MemGetLong(ci + CI_U_L_NEXTRARGS)
    w = wanted
    If w < 0 Then
        w = nextra                         ' get all extra arguments
        CheckStackGCp L, nextra, where
        MemPutLong L + LS_TOP, where + nextra * SV_SIZE
    End If
    i = 0
    Do While i < w And i < nextra
        setobjs2s L, where + i * SV_SIZE, _
                   MemGetLong(ci + CI_FUNC) - nextra * SV_SIZE + i * SV_SIZE
        i = i + 1
    Loop
    Do While i < w                         ' complete with nil
        setnilvalue where + i * SV_SIZE
        i = i + 1
    Loop
End Sub
