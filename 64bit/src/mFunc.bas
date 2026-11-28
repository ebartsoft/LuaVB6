Attribute VB_Name = "mFunc"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\lfunc.c (299 lines)
' Header : lfunc.h
' Role   : Prototypes, closures and upvalues
' Status : WIP - closures, upvalues and prototypes translated
'
' Function checklist (source line, C name):
'   [x]    32  luaF_newCclosure
'   [x]    40  luaF_newLclosure
'   [x]    53  luaF_initupvals
'   [x]    70  newupval
'   [x]    92  luaF_findupval
'   [ ]   112  callclosemethod    (needs luaT_gettmbyobj + luaD_call)
'   [ ]   130  checkclosemth      (needs luaG_findlocal)
'   [ ]   148  prepcallclosemth   (needs luaD_seterrorobj)
'   [ ]   173  luaF_newtbcupval   (needs the tbc list)
'   [x]   187  luaF_unlinkupval
'   [x]   198  luaF_closeupval
'   [ ]   218  poptbclist
'   [ ]   232  luaF_close
'   [x]   245  luaF_newproto
'   [x]   272  luaF_freeproto
'   [x]   288  luaF_getlocalname
'
' The to-be-closed variable group is deferred until mTM/mDo/mDebug can call
' metamethods. The upvalue functions above are complete and only need the GC
' barriers, which are staged as no-ops in mGC until the collector exists.
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'===============================================================================
Option Explicit

' lfunc.h:13-19  sizeVBclosure/sizeCclosure/sizeLclosure
' sizeCclosure(n) = offsetof(CClosure, upvalue) + sizeof(TValue)*n
Public Function sizeCclosure(ByVal n As Long) As Long
    sizeCclosure = CC_UPVALUE + TV_SIZE * n
End Function

' sizeVBclosure is the same layout; luaF_newVBclosure is commented out in the
' reference C source, but lapi.c still constructs these objects.
Public Function sizeVBclosure(ByVal n As Long) As Long
    sizeVBclosure = CC_UPVALUE + TV_SIZE * n
End Function

' sizeLclosure(n) = offsetof(LClosure, upvals) + sizeof(TValue*)*n
Public Function sizeLclosure(ByVal n As Long) As Long
    sizeLclosure = LC_UPVALS + 4 * n
End Function

'--- closures ------------------------------------------------------------------

' lfunc.c:32  CClosure *luaF_newCclosure (lua_State *L, int nupvals)
Public Function luaF_newCclosure(ByVal L As Long, ByVal nupvals As Long) As Long
    Dim c As Long
    c = luaC_newobj(L, LUA_VCCL, sizeCclosure(nupvals))
    MemPutByte c + CC_NUPVALUES, nupvals
    luaF_newCclosure = c
End Function

' lfunc.c:40  LClosure *luaF_newLclosure (lua_State *L, int nupvals)
Public Function luaF_newLclosure(ByVal L As Long, ByVal nupvals As Long) As Long
    Dim c As Long
    c = luaC_newobj(L, LUA_VLCL, sizeLclosure(nupvals))
    MemPutLong c + LC_P, 0
    MemPutByte c + LC_NUPVALUES, nupvals
    Do While nupvals > 0
        nupvals = nupvals - 1
        MemPutLong c + LC_UPVALS + nupvals * 4, 0
    Loop
    luaF_newLclosure = c
End Function

' lfunc.c:53  void luaF_initupvals (lua_State *L, LClosure *cl)
Public Sub luaF_initupvals(ByVal L As Long, ByVal cl As Long)
    Dim i As Long
    Dim o As Long
    Dim uv As Long
    Dim n As Long

    n = MemGetByte(cl + LC_NUPVALUES)
    For i = 0 To n - 1
        o = luaC_newobj(L, LUA_VUPVAL, UV_SIZE)
        uv = o
        MemPutLong uv + UV_V, uv + UV_VALUE   ' make it closed
        setnilvalue uv + UV_VALUE
        MemPutLong cl + LC_UPVALS + i * 4, uv
        luaC_objbarrier L, cl, uv
    Next i
End Sub

'--- upvalues ------------------------------------------------------------------

' #define isintwups(L) (L->twups != L)
Private Function isintwups(ByVal L As Long) As Boolean
    isintwups = (MemGetLong(L + LS_TWUPS) <> L)
End Function

' #define uplevel(up) check_exp(upisopen(up), cast(StkId, (up)->v.p))
Private Function uplevel(ByVal uv As Long) As Long
    uplevel = MemGetLong(uv + UV_V)
End Function

' lfunc.c:70  static UpVal *newupval (lua_State *L, StkId level, UpVal **prev)
' 'prev' is the address of the list link (L->openupval or &p->u.open.next).
Private Function newupval(ByVal L As Long, ByVal level As Long, ByVal prev As Long) As Long
    Dim o As Long
    Dim uv As Long
    Dim nxt As Long

    o = luaC_newobj(L, LUA_VUPVAL, UV_SIZE)
    uv = o
    nxt = MemGetLong(prev)
    MemPutLong uv + UV_V, s2v(level)                  ' value lives in the stack
    MemPutLong uv + UV_OPEN_NEXT, nxt                 ' link into the list
    MemPutLong uv + UV_OPEN_PREVIOUS, prev
    If nxt <> 0 Then
        MemPutLong nxt + UV_OPEN_PREVIOUS, uv + UV_OPEN_NEXT
    End If
    MemPutLong prev, uv
    If Not isintwups(L) Then                          ' not in twups list?
        MemPutLong L + LS_TWUPS, MemGetLong(G_(L) + GS_TWUPS)
        MemPutLong G_(L) + GS_TWUPS, L
    End If
    newupval = uv
End Function

' lfunc.c:92  UpVal *luaF_findupval (lua_State *L, StkId level)
Public Function luaF_findupval(ByVal L As Long, ByVal level As Long) As Long
    Dim pp As Long
    Dim p As Long

    pp = L + LS_OPENUPVAL                            ' &L->openupval
    Do
        p = MemGetLong(pp)
        If p = 0 Then Exit Do
        If uplevel(p) < level Then Exit Do
        If uplevel(p) = level Then                   ' corresponding upvalue?
            luaF_findupval = p
            Exit Function
        End If
        pp = p + UV_OPEN_NEXT                        ' &p->u.open.next
    Loop
    ' not found: create a new upvalue after 'pp'
    luaF_findupval = newupval(L, level, pp)
End Function

' lfunc.c:187  void luaF_unlinkupval (UpVal *uv)
Public Sub luaF_unlinkupval(ByVal uv As Long)
    MemPutLong MemGetLong(uv + UV_OPEN_PREVIOUS), MemGetLong(uv + UV_OPEN_NEXT)
    If MemGetLong(uv + UV_OPEN_NEXT) <> 0 Then
        MemPutLong MemGetLong(uv + UV_OPEN_NEXT) + UV_OPEN_PREVIOUS, _
                   MemGetLong(uv + UV_OPEN_PREVIOUS)
    End If
End Sub

' lfunc.c:198  void luaF_closeupval (lua_State *L, StkId level)
Public Sub luaF_closeupval(ByVal L As Long, ByVal level As Long)
    Dim uv As Long
    Dim upl As Long
    Dim slot As Long

    Do
        uv = MemGetLong(L + LS_OPENUPVAL)
        If uv = 0 Then Exit Do
        upl = uplevel(uv)
        If upl < level Then Exit Do
        slot = uv + UV_VALUE                         ' new position for value
        luaF_unlinkupval uv                          ' remove from openupval list
        setobj L, slot, MemGetLong(uv + UV_V)        ' move value to upvalue slot
        MemPutLong uv + UV_V, slot                   ' value lives here now
        If Not iswhite(uv) Then                      ' neither white nor dead?
            ' nw2black: closed upvalues cannot be gray
            MemPutByte uv + UV_MARKED, MemGetByte(uv + UV_MARKED) Or BLACKMASK
            luaC_barrier L, uv, slot
        End If
    Loop
End Sub

' lfunc.c:112  static void callclosemethod (lua_State *L, TValue *obj,
'                                        TValue *err, int yy)
Private Sub callclosemethod(ByVal L As Long, ByVal obj As Long, ByVal errObj As Long, ByVal yy As Long)
    Dim top As Long
    Dim tm As Long
    top = MemGetLong(L + LS_TOP)
    tm = luaT_gettmbyobj(L, obj, TM_CLOSE)
    setobj2s L, top, tm                        ' will call metamethod...
    setobj2s L, top + SV_SIZE, obj             ' with 'self' as 1st argument
    setobj2s L, top + 2 * SV_SIZE, errObj      ' and error msg. as 2nd argument
    MemPutLong L + LS_TOP, top + 3 * SV_SIZE   ' add function and arguments
    If yy <> 0 Then
        luaD_call L, top, 0
    Else
        luaD_callnoyield L, top, 0
    End If
End Sub

' lfunc.c:130  static void checkclosemth (lua_State *L, StkId level)
Private Sub checkclosemth(ByVal L As Long, ByVal level As Long)
    Dim tm As Long
    Dim idx As Long
    Dim vname As Long
    tm = luaT_gettmbyobj(L, s2v(level), TM_CLOSE)
    If ttisnil(tm) Then                       ' no metamethod?
        idx = (level - MemGetLong(MemGetLong(L + LS_CI) + CI_FUNC)) \ SV_SIZE
        vname = luaG_findlocal(L, MemGetLong(L + LS_CI), idx, 0)
        If vname = 0 Then
            luaG_runerror L, "variable '?' got a non-closable value"
        Else
            luaG_runerror L, "variable '" & CStringA(vname) & "' got a non-closable value"
        End If
    End If
End Sub

' lfunc.c:148  static void prepcallclosemth (lua_State *L, StkId level,
'                                           int status, int yy)
Private Sub prepcallclosemth(ByVal L As Long, ByVal level As Long, ByVal status As Long, ByVal yy As Long)
    Dim uv As Long
    Dim errObj As Long
    uv = s2v(level)                            ' value being closed
    If status = CLOSEKTOP Then
        errObj = G_(L) + GS_NILVALUE           ' error object is nil
    Else                                       ' 'luaD_seterrorobj' sets top
        errObj = s2v(level + SV_SIZE)          ' error object goes after 'uv'
        luaD_seterrorobj L, status, level + SV_SIZE
    End If
    callclosemethod L, uv, errObj, yy
End Sub

' lfunc.c:166  #define MAXDELTA ((256ul << ((sizeof(...delta) - 1) * 8)) - 1)
Private Function MAXDELTA() As Long
    MAXDELTA = 65535                            ' 256 << 8 - 1 for 16-bit delta
End Function

' lfunc.c:173  void luaF_newtbcupval (lua_State *L, StkId level)
Public Sub luaF_newtbcupval(ByVal L As Long, ByVal level As Long)
    If l_isfalse(s2v(level)) Then Exit Sub      ' false doesn't need to be closed
    checkclosemth L, level                      ' value must have a close method
    Do While ((level - MemGetLong(L + LS_TBCLIST)) \ SV_SIZE) > MAXDELTA
        MemPutLong L + LS_TBCLIST, MemGetLong(L + LS_TBCLIST) + MAXDELTA * SV_SIZE
        MemPutUShort MemGetLong(L + LS_TBCLIST) + SV_TBC_DELTA, 0
    Loop
    MemPutUShort level + SV_TBC_DELTA, (level - MemGetLong(L + LS_TBCLIST)) \ SV_SIZE
    MemPutLong L + LS_TBCLIST, level
End Sub

' lfunc.c:218  static void poptbclist (lua_State *L)
Private Sub poptbclist(ByVal L As Long)
    Dim tbc As Long
    tbc = MemGetLong(L + LS_TBCLIST)
    tbc = tbc - MemGetUShort(tbc + SV_TBC_DELTA) * SV_SIZE
    Do While tbc > MemGetLong(L + LS_STACK)
        If MemGetUShort(tbc + SV_TBC_DELTA) <> 0 Then Exit Do
        tbc = tbc - MAXDELTA * SV_SIZE          ' remove dummy nodes
    Loop
    MemPutLong L + LS_TBCLIST, tbc
End Sub

' lfunc.c:232  StkId luaF_close (lua_State *L, StkId level, int status, int yy)
Public Function luaF_close(ByVal L As Long, ByVal level As Long, ByVal status As Long, ByVal yy As Long) As Long
    Dim levelrel As Long
    Dim tbc As Long
    levelrel = level - MemGetLong(L + LS_STACK)  ' savestack
    luaF_closeupval L, level                     ' first, close the upvalues
    Do While MemGetLong(L + LS_TBCLIST) >= level ' traverse tbc's down to 'level'
        tbc = MemGetLong(L + LS_TBCLIST)         ' get variable index
        poptbclist L                             ' remove it from list
        prepcallclosemth L, tbc, status, yy      ' close variable
        level = MemGetLong(L + LS_STACK) + levelrel  ' restorestack
    Loop
    luaF_close = level
End Function

'--- prototypes ----------------------------------------------------------------

' lfunc.c:245  Proto *luaF_newproto (lua_State *L)
Public Function luaF_newproto(ByVal L As Long) As Long
    Dim f As Long
    f = luaC_newobj(L, LUA_VPROTO, P_SIZE)
    ' All payload fields start as NULL/0. Do not clear the CommonHeader at
    ' offsets 0..5 (next/tt/marked), which luaC_newobj just initialised.
    MemZero f + P_NUMPARAMS, P_SIZE - P_NUMPARAMS
    luaF_newproto = f
End Function

' lfunc.c:272  void luaF_freeproto (lua_State *L, Proto *f)
Public Sub luaF_freeproto(ByVal L As Long, ByVal f As Long)
    luaM_freearray L, MemGetLong(f + P_CODE), MemGetLong(f + P_SIZECODE), 4
    luaM_freearray L, MemGetLong(f + P_P), MemGetLong(f + P_SIZEP), 4
    luaM_freearray L, MemGetLong(f + P_K), MemGetLong(f + P_SIZEK), TV_SIZE
    luaM_freearray L, MemGetLong(f + P_LINEINFO), MemGetLong(f + P_SIZELINEINFO), 1
    luaM_freearray L, MemGetLong(f + P_ABSLINEINFO), MemGetLong(f + P_SIZEAbslineinfo), ALI_SIZE
    luaM_freearray L, MemGetLong(f + P_LOCVARS), MemGetLong(f + P_SIZELOCVARS), LV_SIZE
    luaM_freearray L, MemGetLong(f + P_UPVALUES), MemGetLong(f + P_SIZEUPVALUES), UVD_SIZE
    luaM_free L, f, P_SIZE
End Sub

'--- debug information ---------------------------------------------------------

' lfunc.c:288  const char *luaF_getlocalname (const Proto *f, int local_number,
'                                             int pc)
Public Function luaF_getlocalname(ByVal f As Long, ByVal local_number As Long, ByVal pc As Long) As Long
    Dim i As Long
    Dim lv As Long

    i = 0
    Do While i < MemGetLong(f + P_SIZELOCVARS)
        lv = MemGetLong(f + P_LOCVARS) + i * LV_SIZE
        If MemGetLong(lv + LV_STARTPC) > pc Then Exit Do
        If pc < MemGetLong(lv + LV_ENDPC) Then       ' is variable active?
            local_number = local_number - 1
            If local_number = 0 Then
                luaF_getlocalname = getstr(MemGetLong(lv + LV_VARNAME))
                Exit Function
            End If
        End If
        i = i + 1
    Loop
    ' returns NULL when not found
End Function
