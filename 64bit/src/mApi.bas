Attribute VB_Name = "mApi"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\lapi.c (1278 lines)
' Header : lapi.h
' Role   : Public C API: stack, access, push/get/set, table access, calls
' Status : WIP - stack/value/table/call core translated
'
' Function checklist (source line, C name):
'   [x]    63  index2value
'   [x]    98  index2stack
'   [x]   114  lua_checkstack
'   [x]   131  lua_xmove          (needs two threads; straightforward, pending)
'   [x]   147  lua_atpanic
'   [x]   157  lua_version
'   [x]   172  lua_absindex
'   [x]   179  lua_gettop
'   [x]   184  lua_settop
'   [x]   212  lua_closeslot
'   [x]   230  reverse
'   [x]   244  lua_rotate
'   [x]   258  lua_copy
'   [x]   273  lua_pushvalue
'   [x]   287  lua_type
'   [x]   293  lua_typename
'   [x]   300  lua_iscfunction
'   [x]   306  lua_isinteger
'   [x]   312  lua_isnumber
'   [x]   319  lua_isstring
'   [x]   325  lua_isuserdata
'   [x]   331  lua_rawequal
'   [x]   338  lua_arith
'   [x]   354  lua_compare
'   [x]   374  lua_stringtonumber
'   [x]   382  lua_tonumberx
'   [x]   392  lua_tointegerx
'   [x]   402  lua_toboolean
'   [x]   408  lua_tolstring
'   [x]   429  lua_rawlen
'   [x]   441  lua_tocfunction
'   [x]   450  touserdata
'   [x]   459  lua_touserdata
'   [x]   465  lua_tothread
'   [x]   478  lua_topointer
'   [x]   501  lua_pushnil
'   [x]   509  lua_pushnumber
'   [x]   517  lua_pushinteger
'   [x]   530  lua_pushlstring
'   [x]   542  lua_pushstring
'   [x]   570  lua_pushfstring     (0-arg form)
'   [x]   608  lua_pushcclosure
'   [x]   634  lua_pushboolean
'   [x]   645  lua_pushlightuserdata
'   [x]   653  lua_pushthread
'   [x]   668  auxgetstr
'   [x]   695  lua_getglobal
'   [x]   703  lua_gettable
'   [x]   718  lua_getfield
'   [x]   724  lua_geti
'   [x]   743  finishrawget
'   [x]   754  gettable
'   [x]   761  lua_rawget
'   [x]   773  lua_rawgeti
'   [x]   781  lua_rawgetp
'   [x]   791  lua_createtable
'   [x]   804  lua_getmetatable
'   [x]   831  lua_getiuservalue
'   [x]   858  auxsetstr
'   [x]   876  lua_setglobal
'   [x]   884  lua_settable
'   [x]   900  lua_setfield
'   [x]   906  lua_seti
'   [x]   925  aux_rawset
'   [x]   938  lua_rawset
'   [x]   943  lua_rawsetp
'   [x]   950  lua_rawseti
'   [x]   962  lua_setmetatable
'   [x]  1002  lua_setiuservalue
'   [x]  1033  lua_callk
'   [x]  1065  f_call
'   [x]  1072  lua_pcallk
'   [x]  1115  lua_load
'   [x]  1138  lua_dump
'   [x]  1153  lua_status
'   [ ]  1161  lua_gc             (collector pending)
'   [x]  1266  lua_error
'   [x]  1281  lua_next
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'===============================================================================
Option Explicit

' Cached C string constants (stable pointers; live for the process lifetime).
Private mEmptyStringCache As Long
Private mNoNameCache As Long
Private mWatermark(0 To 13) As Byte
Private mWatermarkInit As Boolean

' #define ispseudo(i) ((i) <= LUA_REGISTRYINDEX)
Private Function ispseudo(ByVal idx As Long) As Boolean
    ispseudo = (idx <= LUA_REGISTRYINDEX)
End Function

' #define isvalid(L,o) (!ttisnil(o) || o != &G(L)->nilvalue)
Private Function isvalid(ByVal L As Long, ByVal o As Long) As Boolean
    isvalid = ((Not ttisnil(o)) Or (o <> G_(L) + GS_NILVALUE))
End Function

' #define api_incr_top(L) { L->top.p++; ... }
Private Sub apiIncrTop(ByVal L As Long)
    MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) + SV_SIZE
End Sub

'--- index conversion ----------------------------------------------------------

' lapi.c:63  static TValue *index2value (lua_State *L, int idx)
Private Function index2value(ByVal L As Long, ByVal idx As Long) As Long
    Dim ci As Long
    Dim o As Long
    Dim func As Long
    Dim up As Long
    Dim c As Long

    ci = MemGetLong(L + LS_CI)
    func = MemGetLong(ci + CI_FUNC)
    If idx > 0 Then
        o = func + idx * SV_SIZE
        If o >= MemGetLong(L + LS_TOP) Then
            index2value = G_(L) + GS_NILVALUE
        Else
            index2value = s2v(o)
        End If
    ElseIf Not ispseudo(idx) Then
        index2value = s2v(MemGetLong(L + LS_TOP) + idx * SV_SIZE)
    ElseIf idx = LUA_REGISTRYINDEX Then
        index2value = G_(L) + GS_L_REGISTRY
    Else
        up = LUA_REGISTRYINDEX - idx
        If ttisCclosure(s2v(func)) Then
            c = clCvalue(s2v(func))
            If up <= MemGetByte(c + CC_NUPVALUES) Then
                index2value = c + CC_UPVALUE + (up - 1) * TV_SIZE
            Else
                index2value = G_(L) + GS_NILVALUE
            End If
        Else
            index2value = G_(L) + GS_NILVALUE
        End If
    End If
End Function

' lapi.c:98  l_sinline StkId index2stack (lua_State *L, int idx)
Private Function index2stack(ByVal L As Long, ByVal idx As Long) As Long
    Dim func As Long
    func = MemGetLong(MemGetLong(L + LS_CI) + CI_FUNC)
    If idx > 0 Then
        index2stack = func + idx * SV_SIZE
    Else
        index2stack = MemGetLong(L + LS_TOP) + idx * SV_SIZE
    End If
End Function

'--- stack manipulation --------------------------------------------------------

' lapi.c:114  int lua_checkstack (lua_State *L, int n)
Public Function lua_checkstack(ByVal L As Long, ByVal n As Long) As Long
    Dim res As Long
    Dim ci As Long
    Dim oldtop As Long

    ci = MemGetLong(L + LS_CI)
    If (MemGetLong(L + LS_STACK_LAST) - MemGetLong(L + LS_TOP)) > n * SV_SIZE Then
        res = 1
    Else
        oldtop = MemGetLong(L + LS_TOP)
        If luaD_growstack(L, n, 0) Then res = 1 Else res = 0
    End If
    If res <> 0 Then
        ci = MemGetLong(L + LS_CI)
        If MemGetLong(ci + CI_TOP) < MemGetLong(L + LS_TOP) + n * SV_SIZE Then
            MemPutLong ci + CI_TOP, MemGetLong(L + LS_TOP) + n * SV_SIZE
        End If
    End If
    lua_checkstack = res
End Function

' lapi.c:131  void lua_xmove (lua_State *from, lua_State *to, int n)
Public Sub lua_xmove(ByVal fromL As Long, ByVal toL As Long, ByVal n As Long)
    Dim i As Long
    If fromL = toL Then Exit Sub
    MemPutLong fromL + LS_TOP, MemGetLong(fromL + LS_TOP) - n * SV_SIZE
    For i = 0 To n - 1
        setobjs2s toL, MemGetLong(toL + LS_TOP), MemGetLong(fromL + LS_TOP) + i * SV_SIZE
        MemPutLong toL + LS_TOP, MemGetLong(toL + LS_TOP) + SV_SIZE
    Next i
End Sub

' lapi.c:147  lua_CFunction lua_atpanic (lua_State *L, lua_CFunction panicf)
Public Function lua_atpanic(ByVal L As Long, ByVal panicf As Long) As Long
    Dim old As Long
    old = MemGetLong(G_(L) + GS_PANIC)
    MemPutLong G_(L) + GS_PANIC, panicf
    lua_atpanic = old
End Function

' lapi.c:157  lua_Number lua_version (lua_State *L)
Public Function lua_version_api(ByVal L As Long) As Double
    lua_version_api = CDbl(LUA_VERSION_NUM)
End Function

' lapi.c:172  int lua_absindex (lua_State *L, int idx)
Public Function lua_absindex(ByVal L As Long, ByVal idx As Long) As Long
    If idx > 0 Or ispseudo(idx) Then
        lua_absindex = idx
    Else
        lua_absindex = ((MemGetLong(L + LS_TOP) - MemGetLong(MemGetLong(L + LS_CI) + CI_FUNC)) \ SV_SIZE) + idx
    End If
End Function

' lapi.c:179  int lua_gettop (lua_State *L)
Public Function lua_gettop(ByVal L As Long) As Long
    lua_gettop = ((MemGetLong(L + LS_TOP) - MemGetLong(MemGetLong(L + LS_CI) + CI_FUNC)) \ SV_SIZE) - 1
End Function

' lapi.c:184  void lua_settop (lua_State *L, int idx)
Public Sub lua_settop(ByVal L As Long, ByVal idx As Long)
    Dim ci As Long
    Dim func As Long
    Dim top As Long
    Dim newtop As Long
    Dim p As Long

    ci = MemGetLong(L + LS_CI)
    func = MemGetLong(ci + CI_FUNC)
    top = MemGetLong(L + LS_TOP)
    If idx >= 0 Then
        newtop = func + SV_SIZE + idx * SV_SIZE
        p = top
        Do While p < newtop
            setnilvalue p
            p = p + SV_SIZE
        Loop
    Else
        newtop = top + (idx + 1) * SV_SIZE
    End If
    If newtop < top Then
        If MemGetLong(L + LS_TBCLIST) >= newtop Then
            newtop = luaF_close(L, newtop, CLOSEKTOP, 0)
        End If
    End If
    MemPutLong L + LS_TOP, newtop
End Sub

' lapi.c:212  void lua_closeslot (lua_State *L, int idx)
Public Sub lua_closeslot(ByVal L As Long, ByVal idx As Long)
    Dim level As Long
    level = index2stack(L, idx)
    level = luaF_close(L, level, CLOSEKTOP, 0)
    setnilvalue s2v(level)
End Sub

' lapi.c:230  l_sinline void reverse (lua_State *L, StkId from, StkId to)
Private Sub reverse(ByVal L As Long, ByVal pfrom As Long, ByVal pto As Long)
    Dim tmp(0 To TV_SIZE - 1) As Byte
    Dim t As Long
    Do While pfrom < pto
        ' swap the two TValues
        MemCopy VarPtr(tmp(0)), pfrom, TV_SIZE
        MemCopy pfrom, pto, TV_SIZE
        MemCopy pto, VarPtr(tmp(0)), TV_SIZE
        pfrom = pfrom + SV_SIZE
        pto = pto - SV_SIZE
    Loop
End Sub

' lapi.c:244  void lua_rotate (lua_State *L, int idx, int n)
Public Sub lua_rotate(ByVal L As Long, ByVal idx As Long, ByVal n As Long)
    Dim p As Long
    Dim t As Long
    Dim m As Long

    t = MemGetLong(L + LS_TOP) - SV_SIZE
    p = index2stack(L, idx)
    If n >= 0 Then
        m = t - n * SV_SIZE
    Else
        m = p - n * SV_SIZE - SV_SIZE
    End If
    reverse L, p, m
    reverse L, m + SV_SIZE, t
    reverse L, p, t
End Sub

' lapi.c:258  void lua_copy (lua_State *L, int fromidx, int toidx)
Public Sub lua_copy(ByVal L As Long, ByVal fromidx As Long, ByVal toidx As Long)
    Dim fr As Long
    Dim to_ As Long
    fr = index2value(L, fromidx)
    to_ = index2value(L, toidx)
    If isvalid(L, to_) Then setobj L, to_, fr
End Sub

' lapi.c:273  void lua_pushvalue (lua_State *L, int idx)
Public Sub lua_pushvalue(ByVal L As Long, ByVal idx As Long)
    setobj2s L, MemGetLong(L + LS_TOP), index2value(L, idx)
    apiIncrTop L
End Sub

'--- access functions ----------------------------------------------------------

' lapi.c:287  int lua_type (lua_State *L, int idx)
Public Function lua_type(ByVal L As Long, ByVal idx As Long) As Long
    Dim o As Long
    o = index2value(L, idx)
    If isvalid(L, o) Then lua_type = ttype(o) Else lua_type = LUA_TNONE
End Function

' lapi.c:293  const char *lua_typename (lua_State *L, int t)
Public Function lua_typename(ByVal L As Long, ByVal t As Long) As Long
    lua_typename = ttypename(t)
End Function

' lapi.c:300  int lua_iscfunction (lua_State *L, int idx)
Public Function lua_iscfunction(ByVal L As Long, ByVal idx As Long) As Long
    Dim o As Long
    o = index2value(L, idx)
    If ttislcf(o) Or ttisCclosure(o) Then lua_iscfunction = 1
End Function

' lapi.c:306  int lua_isinteger (lua_State *L, int idx)
Public Function lua_isinteger(ByVal L As Long, ByVal idx As Long) As Long
    If ttisinteger(index2value(L, idx)) Then lua_isinteger = 1
End Function

' lapi.c:312  int lua_isnumber (lua_State *L, int idx)
Public Function lua_isnumber(ByVal L As Long, ByVal idx As Long) As Long
    Dim n As Double
    If tonumber(index2value(L, idx), n) Then lua_isnumber = 1
End Function

' lapi.c:319  int lua_isstring (lua_State *L, int idx)
Public Function lua_isstring(ByVal L As Long, ByVal idx As Long) As Long
    Dim o As Long
    o = index2value(L, idx)
    If ttisstring(o) Or ttisnumber(o) Then lua_isstring = 1
End Function

' lapi.c:325  int lua_isuserdata (lua_State *L, int idx)
Public Function lua_isuserdata(ByVal L As Long, ByVal idx As Long) As Long
    Dim o As Long
    o = index2value(L, idx)
    If ttisfulluserdata(o) Or ttislightuserdata(o) Then lua_isuserdata = 1
End Function

' lapi.c:331  int lua_rawequal (lua_State *L, int index1, int index2)
Public Function lua_rawequal(ByVal L As Long, ByVal index1 As Long, ByVal index2 As Long) As Long
    Dim o1 As Long
    Dim o2 As Long
    o1 = index2value(L, index1)
    o2 = index2value(L, index2)
    If isvalid(L, o1) And isvalid(L, o2) Then
        If luaV_equalobj(0, o1, o2) Then lua_rawequal = 1
    End If
End Function

' lapi.c:338  void lua_arith (lua_State *L, int op)
Public Sub lua_arith(ByVal L As Long, ByVal op As Long)
    Dim top As Long
    If op <> LUA_OPUNM And op <> LUA_OPBNOT Then
        ' two operands expected
    Else
        top = MemGetLong(L + LS_TOP)
        setobjs2s L, top, top - SV_SIZE
        apiIncrTop L
    End If
    top = MemGetLong(L + LS_TOP)
    luaO_arith L, op, s2v(top - 2 * SV_SIZE), s2v(top - SV_SIZE), top - 2 * SV_SIZE
    MemPutLong L + LS_TOP, top - SV_SIZE
End Sub

' lapi.c:354  int lua_compare (lua_State *L, int index1, int index2, int op)
Public Function lua_compare(ByVal L As Long, ByVal index1 As Long, ByVal index2 As Long, ByVal op As Long) As Long
    Dim o1 As Long
    Dim o2 As Long
    Dim i As Long

    o1 = index2value(L, index1)
    o2 = index2value(L, index2)
    If isvalid(L, o1) And isvalid(L, o2) Then
        Select Case op
            Case LUA_OPEQ
                If luaV_equalobj(L, o1, o2) Then i = 1
            Case LUA_OPLT
                If luaV_lessthan(L, o1, o2) Then i = 1
            Case LUA_OPLE
                If luaV_lessequal(L, o1, o2) Then i = 1
        End Select
    End If
    lua_compare = i
End Function

' lapi.c:374  size_t lua_stringtonumber (lua_State *L, const char *s)
Public Function lua_stringtonumber(ByVal L As Long, ByVal s As Long) As Long
    Dim sz As Long
    sz = luaO_str2num(s, MemGetLong(L + LS_TOP))
    If sz <> 0 Then
        apiIncrTop L
        lua_stringtonumber = sz
    End If
End Function

' lapi.c:382  lua_Number lua_tonumberx (lua_State *L, int idx, int *pisnum)
Public Function lua_tonumberx(ByVal L As Long, ByVal idx As Long, ByVal pisnum As Long) As Double
    Dim n As Double
    Dim o As Long
    Dim res As Boolean
    o = index2value(L, idx)
    res = tonumber(o, n)
    If pisnum <> 0 Then
        If res Then MemPutLong pisnum, 1 Else MemPutLong pisnum, 0
    End If
    If res Then lua_tonumberx = n
End Function

' lapi.c:392  lua_Integer lua_tointegerx (lua_State *L, int idx, int *pisnum)
' 32-bit compatibility view: values outside the signed 32-bit range are
' reported as "not an integer" (strict; never silently truncates).
Public Function lua_tointegerx(ByVal L As Long, ByVal idx As Long, ByVal pisnum As Long) As Long
    Dim v As Currency
    Dim o As Long
    Dim res As Boolean
    o = index2value(L, idx)
    res = luaV_tointeger64(o, v, F2Ieq)
    If res Then res = I64InLongRange(v)
    If pisnum <> 0 Then
        If res Then MemPutLong pisnum, 1 Else MemPutLong pisnum, 0
    End If
    If res Then lua_tointegerx = I64Lo(v)
End Function

' lapi.c:392  lua_Integer lua_tointegerx (lua_State *L, int idx, int *pisnum)
' Explicit 64-bit API: returns the raw 64-bit Currency carrier.
Public Function lua_tointegerx64(ByVal L As Long, ByVal idx As Long, ByVal pisnum As Long) As Currency
    Dim v As Currency
    Dim o As Long
    Dim res As Boolean
    o = index2value(L, idx)
    res = luaV_tointeger64(o, v, F2Ieq)
    If pisnum <> 0 Then
        If res Then MemPutLong pisnum, 1 Else MemPutLong pisnum, 0
    End If
    If res Then lua_tointegerx64 = v
End Function

Public Function lua_tointeger64(ByVal L As Long, ByVal idx As Long) As Currency
    lua_tointeger64 = lua_tointegerx64(L, idx, 0)
End Function

' lua.h:  #define lua_tointeger(L,i) lua_tointegerx(L,(i),NULL)
Public Function lua_tointeger(ByVal L As Long, ByVal idx As Long) As Long
    lua_tointeger = lua_tointegerx(L, idx, 0)
End Function

' lapi.c:402  int lua_toboolean (lua_State *L, int idx)
Public Function lua_toboolean(ByVal L As Long, ByVal idx As Long) As Long
    Dim o As Long
    o = index2value(L, idx)
    If isvalid(L, o) Then
        If Not l_isfalse(o) Then lua_toboolean = 1
    End If
End Function

' lapi.c:408  const char *lua_tolstring (lua_State *L, int idx, size_t *len)
Public Function lua_tolstring(ByVal L As Long, ByVal idx As Long, ByVal lenPtr As Long) As Long
    Dim o As Long
    Dim ts As Long
    o = index2value(L, idx)
    If Not ttisstring(o) Then
        If Not ttisnumber(o) Then Exit Function
        luaO_tostring L, o
        luaC_checkGC L
        o = index2value(L, idx)       ' previous call may reallocate the stack
    End If
    ts = tsvalue(o)
    If lenPtr <> 0 Then MemPutLong lenPtr, tsslen(ts)
    lua_tolstring = getstr(ts)
End Function

' lapi.c:429  lua_Unsigned lua_rawlen (lua_State *L, int idx)
Public Function lua_rawlen(ByVal L As Long, ByVal idx As Long) As Long
    Dim o As Long
    o = index2value(L, idx)
    Select Case ttypetag(o)
        Case LUA_VSHRSTR, LUA_VLNGSTR
            lua_rawlen = tsslen(tsvalue(o))
        Case LUA_VTABLE
            lua_rawlen = luaH_getn(hvalue(o))
        Case LUA_VUSERDATA
            lua_rawlen = MemGetLong(uvalue(o) + UD_LEN)
    End Select
End Function

' lapi.c:441  lua_CFunction lua_tocfunction (lua_State *L, int idx)
Public Function lua_tocfunction(ByVal L As Long, ByVal idx As Long) As Long
    Dim o As Long
    o = index2value(L, idx)
    If ttislcf(o) Then
        lua_tocfunction = fvalue(o)
    ElseIf ttisCclosure(o) Then
        lua_tocfunction = MemGetLong(clCvalue(o) + CC_F)
    End If
End Function

' lapi.c:450  l_sinline void *touserdata (const TValue *o)
Private Function touserdata(ByVal o As Long) As Long
    Select Case ttype(o)
        Case LUA_TUSERDATA
            touserdata = getudatamem(uvalue(o))
        Case LUA_TLIGHTUSERDATA
            touserdata = pvalue(o)
    End Select
End Function

' lapi.c:459  void *lua_touserdata (lua_State *L, int idx)
Public Function lua_touserdata(ByVal L As Long, ByVal idx As Long) As Long
    lua_touserdata = touserdata(index2value(L, idx))
End Function

' lapi.c:465  lua_State *lua_tothread (lua_State *L, int idx)
Public Function lua_tothread(ByVal L As Long, ByVal idx As Long) As Long
    Dim o As Long
    o = index2value(L, idx)
    If ttisthread(o) Then lua_tothread = thvalue(o) Else lua_tothread = 0
End Function

' lapi.c:478  const void *lua_topointer (lua_State *L, int idx)
Public Function lua_topointer(ByVal L As Long, ByVal idx As Long) As Long
    Dim o As Long
    o = index2value(L, idx)
    Select Case ttypetag(o)
        Case LUA_VLCF, LUA_VLVBF
            lua_topointer = fvalue(o)
        Case LUA_VUSERDATA, LUA_VLIGHTUSERDATA
            lua_topointer = touserdata(o)
        Case Else
            If iscollectable(o) Then lua_topointer = gcvalue(o)
    End Select
End Function

' lua_isnoneornil from lapi.h:  value at idx is none or nil
Public Function lua_isnoneornil(ByVal L As Long, ByVal idx As Long) As Long
    If lua_type(L, idx) <= 0 Then lua_isnoneornil = 1
End Function

Public Function lua_isnil(ByVal L As Long, ByVal idx As Long) As Long
    If lua_type(L, idx) = LUA_TNIL Then lua_isnil = 1
End Function

Public Function lua_isnone(ByVal L As Long, ByVal idx As Long) As Long
    If lua_type(L, idx) = LUA_TNONE Then lua_isnone = 1
End Function

Public Function lua_isboolean(ByVal L As Long, ByVal idx As Long) As Long
    If lua_type(L, idx) = LUA_TBOOLEAN Then lua_isboolean = 1
End Function

Public Function lua_istable(ByVal L As Long, ByVal idx As Long) As Long
    If lua_type(L, idx) = LUA_TTABLE Then lua_istable = 1
End Function

Public Function lua_isfunction(ByVal L As Long, ByVal idx As Long) As Long
    If lua_type(L, idx) = LUA_TFUNCTION Then lua_isfunction = 1
End Function

Public Function lua_isthread(ByVal L As Long, ByVal idx As Long) As Long
    If lua_type(L, idx) = LUA_TTHREAD Then lua_isthread = 1
End Function

Public Function lua_islightuserdata(ByVal L As Long, ByVal idx As Long) As Long
    If lua_type(L, idx) = LUA_TLIGHTUSERDATA Then lua_islightuserdata = 1
End Function

' #define lua_pop(L,n) lua_settop(L, -(n)-1)
Public Sub lua_pop(ByVal L As Long, ByVal n As Long)
    lua_settop L, -n - 1
End Sub

' #define lua_remove(L,idx) (lua_rotate(L, (idx), -1), lua_pop(L, 1))
Public Sub lua_remove(ByVal L As Long, ByVal idx As Long)
    lua_rotate L, idx, -1
    lua_pop L, 1
End Sub

' #define lua_insert(L,idx) lua_rotate(L, (idx), 1)
Public Sub lua_insert(ByVal L As Long, ByVal idx As Long)
    lua_rotate L, idx, 1
End Sub

' #define lua_replace(L,idx) (lua_copy(L, -1, (idx)), lua_pop(L, 1))
Public Sub lua_replace(ByVal L As Long, ByVal idx As Long)
    lua_copy L, -1, idx
    lua_pop L, 1
End Sub

' #define lua_newtable(L) lua_createtable(L, 0, 0)
Public Sub lua_newtable(ByVal L As Long)
    lua_createtable L, 0, 0
End Sub

' #define lua_pushglobaltable(L) ((void)lua_rawgeti(L, LUA_REGISTRYINDEX, LUA_RIDX_GLOBALS))
Public Sub lua_pushglobaltable(ByVal L As Long)
    lua_rawgeti L, LUA_REGISTRYINDEX, LUA_RIDX_GLOBALS
End Sub

' #define lua_pushcfunction(L,f) lua_pushcclosure(L, (f), 0)
Public Sub lua_pushcfunction(ByVal L As Long, ByVal f As Long)
    lua_pushcclosure L, f, 0
End Sub

' #define lua_tostring(L,i) lua_tolstring(L, (i), NULL)
Public Function lua_tostring(ByVal L As Long, ByVal idx As Long) As Long
    lua_tostring = lua_tolstring(L, idx, 0)
End Function

' lua_call = lua_callk(L, nargs, nresults, 0, NULL)
Public Sub lua_call(ByVal L As Long, ByVal nargs As Long, ByVal nresults As Long)
    lua_callk L, nargs, nresults, 0, 0
End Sub

' lapi.c:501  void lua_pushnil (lua_State *L)
Public Sub lua_pushnil(ByVal L As Long)
    setnilvalue MemGetLong(L + LS_TOP)
    apiIncrTop L
End Sub

' lapi.c:509  void lua_pushnumber (lua_State *L, lua_Number n)
Public Sub lua_pushnumber(ByVal L As Long, ByVal n As Double)
    setfltvalue MemGetLong(L + LS_TOP), n
    apiIncrTop L
End Sub

' lapi.c:517  void lua_pushinteger (lua_State *L, lua_Integer n)
Public Sub lua_pushinteger(ByVal L As Long, ByVal n As Long)
    setivalue64 MemGetLong(L + LS_TOP), I64FromLong(n)
    apiIncrTop L
End Sub

' Explicit 64-bit API: n is a raw 64-bit Currency carrier.
Public Sub lua_pushinteger64(ByVal L As Long, ByVal n As Currency)
    setivalue64 MemGetLong(L + LS_TOP), n
    apiIncrTop L
End Sub

' lapi.c:530  const char *lua_pushlstring (lua_State *L, const char *s, size_t len)
Public Function lua_pushlstring(ByVal L As Long, ByVal s As Long, ByVal len_ As Long) As Long
    Dim ts As Long
    ts = luaS_newlstr(L, s, len_)
    setsvalue L, MemGetLong(L + LS_TOP), ts
    apiIncrTop L
    luaC_checkGC L
    lua_pushlstring = getstr(ts)
End Function

' lapi.c:542  const char *lua_pushstring (lua_State *L, const char *s)
Public Function lua_pushstring(ByVal L As Long, ByVal s As Long) As Long
    Dim ts As Long
    If s = 0 Then
        lua_pushnil L
        Exit Function
    End If
    ts = luaS_new(L, s)
    setsvalue L, MemGetLong(L + LS_TOP), ts
    apiIncrTop L
    luaC_checkGC L
    lua_pushstring = getstr(ts)
End Function

' lapi.c:570  const char *lua_pushfstring (lua_State *L, const char *fmt, ...)
' Zero-argument form; formatted API messages use mObjectLib's wrappers.
Public Function lua_pushfstring(ByVal L As Long, ByVal s As String) As Long
    Dim r As Long
    r = luaO_pushfstring(L, s)
    luaC_checkGC L
    lua_pushfstring = r
End Function

' lapi.c:582  LUA_API void lua_pushvbclosure (lua_State *L, lua_CFunction2 fn, int n)
' A "VB closure" is the project's light VB-function variant (LUA_VLVBF): a raw
' VB6 procedure address (stdcall, signature Function(L As Long) As Long). The
' reference tree disables the closure-with-upvalues path (n > 0), so this
' mirrors it exactly: n = 0 pushes a light VB function; n > 0 is a no-op.
Public Sub lua_pushvbclosure(ByVal L As Long, ByVal fn As Long, ByVal n As Long)
    If n = 0 Then
        setVBfvalue MemGetLong(L + LS_TOP), fn
        apiIncrTop L
    End If
End Sub

' lapi.c:608  void lua_pushcclosure (lua_State *L, lua_CFunction fn, int n)
Public Sub lua_pushcclosure(ByVal L As Long, ByVal fn As Long, ByVal n As Long)
    Dim c As Long
    Dim i As Long
    Dim top As Long

    If n = 0 Then
        setfvalue MemGetLong(L + LS_TOP), fn
    Else
        c = luaF_newCclosure(L, n)
        MemPutLong c + CC_F, fn
        top = MemGetLong(L + LS_TOP)
        For i = 0 To n - 1
            setobj2s L, c + CC_UPVALUE + i * TV_SIZE, top - (n - i) * SV_SIZE
        Next i
        MemPutLong L + LS_TOP, top - n * SV_SIZE
        setclCvalue L, MemGetLong(L + LS_TOP), c
        apiIncrTop L
        luaC_checkGC L
        Exit Sub
    End If
    apiIncrTop L
End Sub

' lapi.c:634  void lua_pushboolean (lua_State *L, int b)
Public Sub lua_pushboolean(ByVal L As Long, ByVal b As Long)
    If b <> 0 Then
        setbtvalue MemGetLong(L + LS_TOP)
    Else
        setbfvalue MemGetLong(L + LS_TOP)
    End If
    apiIncrTop L
End Sub

' lapi.c:645  void lua_pushlightuserdata (lua_State *L, void *p)
Public Sub lua_pushlightuserdata(ByVal L As Long, ByVal p As Long)
    setpvalue MemGetLong(L + LS_TOP), p
    apiIncrTop L
End Sub

' lapi.c:653  int lua_pushthread (lua_State *L)
Public Function lua_pushthread(ByVal L As Long) As Long
    setthvalue L, MemGetLong(L + LS_TOP), L
    apiIncrTop L
    If MemGetLong(G_(L) + GS_MAINTHREAD) = L Then lua_pushthread = 1
End Function

'--- table access --------------------------------------------------------------

' lapi.c:743  l_sinline int finishrawget (lua_State *L, const TValue *val)
Private Function finishrawget(ByVal L As Long, ByVal val As Long) As Long
    If isempty(val) Then
        setnilvalue MemGetLong(L + LS_TOP)
    Else
        setobj2s L, MemGetLong(L + LS_TOP), val
    End If
    apiIncrTop L
    finishrawget = ttype(MemGetLong(L + LS_TOP) - SV_SIZE)
End Function

' lapi.c:754  static Table *gettable (lua_State *L, int idx)
Private Function gettable(ByVal L As Long, ByVal idx As Long) As Long
    Dim t As Long
    t = index2value(L, idx)
    If Not ttistable(t) Then Exit Function
    gettable = hvalue(t)
End Function

' lapi.c:668  l_sinline int auxgetstr (lua_State *L, const TValue *t,
'                                        const char *k)
Private Function auxgetstr(ByVal L As Long, ByVal t As Long, ByVal k As Long) As Long
    Dim slot As Long
    Dim str As Long
    Dim key As Long

    str = luaS_new(L, k)
    slot = 0
    If ttistable(t) Then
        slot = luaH_getstr(hvalue(t), str)
        If Not isempty(slot) Then
            setobj2s L, MemGetLong(L + LS_TOP), slot
            apiIncrTop L
            auxgetstr = ttype(MemGetLong(L + LS_TOP) - SV_SIZE)
            Exit Function
        End If
    End If
    setsvalue2s L, MemGetLong(L + LS_TOP), str
    apiIncrTop L
    key = MemGetLong(L + LS_TOP) - SV_SIZE
    luaV_finishget L, t, key, key, slot
    auxgetstr = ttype(MemGetLong(L + LS_TOP) - SV_SIZE)
End Function

' lapi.c:691  #define getGtable(L) (&hvalue(&G(L)->l_registry)->array[...])
Private Function getGtable(ByVal L As Long) As Long
    Dim reg As Long
    reg = hvalue(G_(L) + GS_L_REGISTRY)
    getGtable = MemGetLong(reg + TB_ARRAY) + (LUA_RIDX_GLOBALS - 1) * SV_SIZE
End Function

' lapi.c:695  int lua_getglobal (lua_State *L, const char *name)
Public Function lua_getglobal(ByVal L As Long, ByVal name As Long) As Long
    lua_getglobal = auxgetstr(L, getGtable(L), name)
End Function

' lapi.c:703  int lua_gettable (lua_State *L, int idx)
Public Function lua_gettable(ByVal L As Long, ByVal idx As Long) As Long
    Dim t As Long
    Dim key As Long
    Dim slot As Long
    Dim h As Long

    t = index2value(L, idx)
    key = MemGetLong(L + LS_TOP) - SV_SIZE
    slot = 0
    If ttistable(t) Then
        h = hvalue(t)
        slot = luaH_get(h, key)
        If Not isempty(slot) Then
            setobj2s L, key, slot
            lua_gettable = ttype(key)
            Exit Function
        End If
    End If
    luaV_finishget L, t, key, key, slot
    lua_gettable = ttype(key)
End Function

' lapi.c:718  int lua_getfield (lua_State *L, int idx, const char *k)
Public Function lua_getfield(ByVal L As Long, ByVal idx As Long, ByVal k As Long) As Long
    Dim ai As Long
    ai = lua_absindex(L, idx)
    lua_pushstring L, k
    lua_getfield = lua_gettable(L, ai)
End Function

' lapi.c:724  int lua_geti (lua_State *L, int idx, lua_Integer n)
Public Function lua_geti(ByVal L As Long, ByVal idx As Long, ByVal n As Long) As Long
    lua_geti = lua_geti64(L, idx, I64FromLong(n))
End Function

Public Function lua_geti64(ByVal L As Long, ByVal idx As Long, ByVal n As Currency) As Long
    Dim ai As Long
    ai = lua_absindex(L, idx)
    lua_pushinteger64 L, n
    lua_geti64 = lua_gettable(L, ai)
End Function

' lapi.c:761  int lua_rawget (lua_State *L, int idx)
Public Function lua_rawget(ByVal L As Long, ByVal idx As Long) As Long
    Dim h As Long
    Dim key As Long
    h = gettable(L, idx)
    key = MemGetLong(L + LS_TOP) - SV_SIZE
    lua_rawget = finishrawget(L, luaH_get(h, key))
End Function

' lapi.c:773  int lua_rawgeti (lua_State *L, int idx, lua_Integer n)
Public Function lua_rawgeti(ByVal L As Long, ByVal idx As Long, ByVal n As Long) As Long
    lua_rawgeti = lua_rawgeti64(L, idx, I64FromLong(n))
End Function

Public Function lua_rawgeti64(ByVal L As Long, ByVal idx As Long, ByVal n As Currency) As Long
    Dim h As Long
    h = gettable(L, idx)
    lua_rawgeti64 = finishrawget(L, luaH_getint64(h, n))
End Function

' lapi.c:781  int lua_rawgetp (lua_State *L, int idx, const void *p)
Public Function lua_rawgetp(ByVal L As Long, ByVal idx As Long, ByVal p As Long) As Long
    Dim h As Long
    Dim key(0 To TV_SIZE - 1) As Byte
    h = gettable(L, idx)
    setpvalue VarPtr(key(0)), p
    lua_rawgetp = finishrawget(L, luaH_get(h, VarPtr(key(0))))
End Function

' lapi.c:791  void lua_createtable (lua_State *L, int narray, int nrec)
Public Sub lua_createtable(ByVal L As Long, ByVal narray As Long, ByVal nrec As Long)
    Dim t As Long
    t = luaH_new(L)
    sethvalue L, MemGetLong(L + LS_TOP), t
    apiIncrTop L
    If narray > 0 Or nrec > 0 Then luaH_resize L, t, narray, nrec
    luaC_checkGC L
End Sub

' lapi.c:804  int lua_getmetatable (lua_State *L, int objindex)
Public Function lua_getmetatable(ByVal L As Long, ByVal objindex As Long) As Long
    Dim o As Long
    Dim mt As Long
    o = index2value(L, objindex)
    Select Case ttype(o)
        Case LUA_TTABLE
            mt = MemGetLong(hvalue(o) + TB_METATABLE)
        Case LUA_TUSERDATA
            mt = MemGetLong(uvalue(o) + UD_METATABLE)
        Case Else
            mt = MemGetLong(G_(L) + GS_MT + ttype(o) * 4)
    End Select
    If mt = 0 Then Exit Function
    sethvalue L, MemGetLong(L + LS_TOP), mt
    apiIncrTop L
    lua_getmetatable = 1
End Function

' lapi.c:831  int lua_getiuservalue (lua_State *L, int idx, int n)
Public Function lua_getiuservalue(ByVal L As Long, ByVal idx As Long, ByVal n As Long) As Long
    Dim o As Long
    o = index2value(L, idx)
    If n <= 0 Or n > MemGetUShort(uvalue(o) + UD_NUVALUE) Then
        setnilvalue MemGetLong(L + LS_TOP)
        lua_getiuservalue = LUA_TNONE
    Else
        setobj2s L, MemGetLong(L + LS_TOP), uvalue(o) + UD_UV + (n - 1) * UD_UV_SIZE
        lua_getiuservalue = ttype(MemGetLong(L + LS_TOP))
    End If
    apiIncrTop L
End Function

' lapi.c:858  static void auxsetstr (lua_State *L, const TValue *t,
'                                        const char *k)
Private Sub auxsetstr(ByVal L As Long, ByVal t As Long, ByVal k As Long)
    Dim slot As Long
    Dim str As Long
    Dim val As Long

    str = luaS_new(L, k)
    slot = 0
    If ttistable(t) Then slot = luaH_getstr(hvalue(t), str)
    If slotHasValue(slot) Then
        val = MemGetLong(L + LS_TOP) - SV_SIZE
        setobj L, slot, val
        MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) - SV_SIZE  ' pop value
    Else
        setsvalue2s L, MemGetLong(L + LS_TOP), str  ' push 'str' as a TValue
        apiIncrTop L
        luaV_finishset L, t, MemGetLong(L + LS_TOP) - SV_SIZE, _
                           MemGetLong(L + LS_TOP) - 2 * SV_SIZE, slot
        MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) - 2 * SV_SIZE
    End If
End Sub

' lapi.c:876  void lua_setglobal (lua_State *L, const char *name)
Public Sub lua_setglobal(ByVal L As Long, ByVal name As Long)
    auxsetstr L, getGtable(L), name
End Sub

' lapi.c:884  void lua_settable (lua_State *L, int idx)
Public Sub lua_settable(ByVal L As Long, ByVal idx As Long)
    Dim t As Long
    Dim key As Long
    Dim val As Long
    Dim slot As Long

    t = index2value(L, idx)
    key = MemGetLong(L + LS_TOP) - 2 * SV_SIZE
    val = MemGetLong(L + LS_TOP) - SV_SIZE
    slot = 0
    If ttistable(t) Then slot = luaH_get(hvalue(t), key)
    luaV_finishset L, t, key, val, slot
    MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) - 2 * SV_SIZE
End Sub

' lapi.c:900  void lua_setfield (lua_State *L, int idx, const char *k)
Public Sub lua_setfield(ByVal L As Long, ByVal idx As Long, ByVal k As Long)
    Dim t As Long
    Dim key(0 To TV_SIZE - 1) As Byte
    Dim ts As Long
    Dim slot As Long
    Dim val As Long
    t = index2value(L, idx)
    ts = luaS_new(L, k)
    setsvalue L, VarPtr(key(0)), ts
    slot = 0
    If ttistable(t) Then slot = luaH_get(hvalue(t), VarPtr(key(0)))
    val = MemGetLong(L + LS_TOP) - SV_SIZE
    luaV_finishset L, t, VarPtr(key(0)), val, slot
    MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) - SV_SIZE
End Sub

' lapi.c:906  void lua_seti (lua_State *L, int idx, lua_Integer n)
Public Sub lua_seti(ByVal L As Long, ByVal idx As Long, ByVal n As Long)
    lua_seti64 L, idx, I64FromLong(n)
End Sub

Public Sub lua_seti64(ByVal L As Long, ByVal idx As Long, ByVal n As Currency)
    Dim t As Long
    Dim key(0 To TV_SIZE - 1) As Byte
    Dim slot As Long
    Dim val As Long
    t = index2value(L, idx)
    setivalue64 VarPtr(key(0)), n
    slot = 0
    If ttistable(t) Then slot = luaH_get(hvalue(t), VarPtr(key(0)))
    val = MemGetLong(L + LS_TOP) - SV_SIZE
    luaV_finishset L, t, VarPtr(key(0)), val, slot
    MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) - SV_SIZE
End Sub

' lapi.c:925  static void aux_rawset (lua_State *L, int idx, TValue *key, int n)
Private Sub aux_rawset(ByVal L As Long, ByVal idx As Long, ByVal key As Long, ByVal n As Long)
    Dim h As Long
    Dim val As Long
    h = gettable(L, idx)
    val = MemGetLong(L + LS_TOP) - SV_SIZE
    luaH_set L, h, key, val
    luaC_barrierback L, h, val
    MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) - n * SV_SIZE
End Sub

' lapi.c:938  void lua_rawset (lua_State *L, int idx)
Public Sub lua_rawset(ByVal L As Long, ByVal idx As Long)
    aux_rawset L, idx, MemGetLong(L + LS_TOP) - 2 * SV_SIZE, 2
End Sub

' lapi.c:943  void lua_rawsetp (lua_State *L, int idx, const void *p)
Public Sub lua_rawsetp(ByVal L As Long, ByVal idx As Long, ByVal p As Long)
    Dim key(0 To TV_SIZE - 1) As Byte
    setpvalue VarPtr(key(0)), p
    aux_rawset L, idx, VarPtr(key(0)), 1
End Sub

' lapi.c:950  void lua_rawseti (lua_State *L, int idx, lua_Integer n)
Public Sub lua_rawseti(ByVal L As Long, ByVal idx As Long, ByVal n As Long)
    lua_rawseti64 L, idx, I64FromLong(n)
End Sub

Public Sub lua_rawseti64(ByVal L As Long, ByVal idx As Long, ByVal n As Currency)
    Dim h As Long
    h = gettable(L, idx)
    luaH_setint64 L, h, n, MemGetLong(L + LS_TOP) - SV_SIZE
    luaC_barrierback L, h, MemGetLong(L + LS_TOP) - SV_SIZE
    MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) - SV_SIZE
End Sub

' lapi.c:962  int lua_setmetatable (lua_State *L, int objindex)
Public Function lua_setmetatable(ByVal L As Long, ByVal objindex As Long) As Long
    Dim o As Long
    Dim mt As Long
    o = index2value(L, objindex)
    If ttisnil(MemGetLong(L + LS_TOP) - SV_SIZE) Then
        mt = 0
    Else
        mt = hvalue(MemGetLong(L + LS_TOP) - SV_SIZE)
    End If
    If ttisnil(o) Then
        lua_setmetatable = 0
        Exit Function
    End If
    Select Case ttype(o)
        Case LUA_TTABLE
            MemPutLong hvalue(o) + TB_METATABLE, mt
            If mt <> 0 Then
                luaC_objbarrier L, hvalue(o), mt
                luaC_checkfinalizer L, hvalue(o), mt
            End If
        Case LUA_TUSERDATA
            MemPutLong uvalue(o) + UD_METATABLE, mt
            If mt <> 0 Then
                luaC_objbarrier L, uvalue(o), mt
                luaC_checkfinalizer L, uvalue(o), mt
            End If
        Case Else
            MemPutLong G_(L) + GS_MT + ttype(o) * 4, mt
    End Select
    MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) - SV_SIZE
    lua_setmetatable = 1
End Function

' lapi.c:1002  int lua_setiuservalue (lua_State *L, int idx, int n)
Public Function lua_setiuservalue(ByVal L As Long, ByVal idx As Long, ByVal n As Long) As Long
    Dim o As Long
    Dim res As Long
    o = index2value(L, idx)
    If Not (n >= 1 And n <= MemGetUShort(uvalue(o) + UD_NUVALUE)) Then
        res = 0                              ' 'n' not in [1, nuvalue]
    Else
        setobj L, uvalue(o) + UD_UV + (n - 1) * UD_UV_SIZE, _
                   MemGetLong(L + LS_TOP) - SV_SIZE
        luaC_barrierback L, uvalue(o), MemGetLong(L + LS_TOP) - SV_SIZE
        res = 1
    End If
    MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) - SV_SIZE
    lua_setiuservalue = res
End Function

'--- to-be-closed / allocator / warning ---------------------------------------

' lapi.c:1298  void lua_toclose (lua_State *L, int idx)
Public Sub lua_toclose(ByVal L As Long, ByVal idx As Long)
    Dim o As Long
    Dim ci As Long
    Dim nresults As Long
    o = index2stack(L, idx)
    ci = MemGetLong(L + LS_CI)
    nresults = MemGetShort(ci + CI_NRESULTS)
    luaF_newtbcupval L, o                    ' create new to-be-closed upvalue
    If Not (nresults < LUA_MULTRET) Then     ' function not marked yet?
        MemPutShort ci + CI_NRESULTS, -nresults - 3  ' codeNresults
    End If
End Sub

' lapi.c:1337  lua_Alloc lua_getallocf (lua_State *L, void **ud)
Public Function lua_getallocf(ByVal L As Long, ByVal ud As Long) As Long
    Dim g As Long
    g = G_(L)
    If ud <> 0 Then MemPutLong ud, MemGetLong(g + GS_UD)
    lua_getallocf = MemGetLong(g + GS_FREALLOC)
End Function

' lapi.c:1347  void lua_setallocf (lua_State *L, lua_Alloc f, void *ud)
Public Sub lua_setallocf(ByVal L As Long, ByVal f As Long, ByVal ud As Long)
    Dim g As Long
    g = G_(L)
    MemPutLong g + GS_UD, ud
    MemPutLong g + GS_FREALLOC, f
End Sub

' lapi.c:1355  void lua_setwarnf (lua_State *L, lua_WarnFunction f, void *ud)
Public Sub lua_setwarnf(ByVal L As Long, ByVal f As Long, ByVal ud As Long)
    Dim g As Long
    g = G_(L)
    MemPutLong g + GS_UD_WARN, ud
    MemPutLong g + GS_WARNF, f
End Sub

' lapi.c:1363  void lua_warning (lua_State *L, const char *msg, int tocont)
Public Sub lua_warning(ByVal L As Long, ByVal msg As Long, ByVal tocont As Long)
    luaE_warning L, msg, tocont
End Sub

' lapi.c:1371  void *lua_newuserdatauv (lua_State *L, size_t size, int nuvalue)
Public Function lua_newuserdatauv(ByVal L As Long, ByVal sz As Long, ByVal nuvalue As Long) As Long
    Dim u As Long
    u = luaS_newudata(L, sz, nuvalue)
    setuvalue L, s2v(MemGetLong(L + LS_TOP)), u
    apiIncrTop L
    luaC_checkGC L
    lua_newuserdatauv = getudatamem(u)
End Function

'--- upvalue access ------------------------------------------------------------

' lapi.c:1385  static const char *aux_upvalue (TValue *fi, int n, TValue **val,
'                                     GCObject **owner)
Private Function aux_upvalue(ByVal fi As Long, ByVal n As Long, ByVal pval As Long, _
                             ByVal powner As Long) As Long
    Dim f As Long
    Dim p As Long
    Dim uv As Long
    Dim name As Long

    Select Case ttypetag(fi)
        Case LUA_VCCL                       ' C closure
            f = clCvalue(fi)
            If Not (n >= 1 And n <= MemGetByte(f + CC_NUPVALUES)) Then Exit Function
            If pval <> 0 Then MemPutLong pval, f + CC_UPVALUE + (n - 1) * TV_SIZE
            If powner <> 0 Then MemPutLong powner, f
            aux_upvalue = mEmptyStringPtr()
        Case LUA_VLCL                       ' Lua closure
            f = clLvalue(fi)
            p = MemGetLong(f + LC_P)
            If Not (n >= 1 And n <= MemGetLong(p + P_SIZEUPVALUES)) Then Exit Function
            uv = MemGetLong(f + LC_UPVALS + (n - 1) * 4)
            If pval <> 0 Then MemPutLong pval, MemGetLong(uv + UV_V)
            If powner <> 0 Then MemPutLong powner, uv
            name = MemGetLong(MemGetLong(p + P_UPVALUES) + (n - 1) * UVD_SIZE + UVD_NAME)
            If name = 0 Then
                aux_upvalue = mNoNamePtr()
            Else
                aux_upvalue = getstr(name)
            End If
    End Select
End Function

' lapi.c:1420  const char *lua_getupvalue (lua_State *L, int funcindex, int n)
Public Function lua_getupvalue(ByVal L As Long, ByVal funcindex As Long, ByVal n As Long) As Long
    Dim name As Long
    Dim val As Long
    val = 0
    name = aux_upvalue(index2value(L, funcindex), n, VarPtr(val), 0)
    If name <> 0 Then
        setobj2s L, MemGetLong(L + LS_TOP), val
        apiIncrTop L
    End If
    lua_getupvalue = name
End Function

' lapi.c:1434  const char *lua_setupvalue (lua_State *L, int funcindex, int n)
Public Function lua_setupvalue(ByVal L As Long, ByVal funcindex As Long, ByVal n As Long) As Long
    Dim name As Long
    Dim val As Long
    Dim owner As Long
    val = 0
    owner = 0
    name = aux_upvalue(index2value(L, funcindex), n, VarPtr(val), VarPtr(owner))
    If name <> 0 Then
        MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) - SV_SIZE
        setobj L, val, MemGetLong(L + LS_TOP)
    End If
    lua_setupvalue = name
End Function

' lapi.c:1453  static UpVal **getupvalref (lua_State *L, int fidx, int n,
'                                      LClosure **pf)
Private Function getupvalref(ByVal L As Long, ByVal fidx As Long, ByVal n As Long, _
                             ByVal pf As Long) As Long
    Dim f As Long
    Dim fi As Long
    fi = index2value(L, fidx)
    f = clLvalue(fi)
    If pf <> 0 Then MemPutLong pf, f
    If n >= 1 And n <= MemGetLong(MemGetLong(f + LC_P) + P_SIZEUPVALUES) Then
        getupvalref = f + LC_UPVALS + (n - 1) * 4   ' address of slot
    Else
        getupvalref = 0                              ' nullup
    End If
End Function

' lapi.c:1467  void *lua_upvalueid (lua_State *L, int fidx, int n)
Public Function lua_upvalueid(ByVal L As Long, ByVal fidx As Long, ByVal n As Long) As Long
    Dim fi As Long
    Dim ref As Long
    Dim f As Long
    fi = index2value(L, fidx)
    Select Case ttypetag(fi)
        Case LUA_VLCL                       ' Lua closure
            ref = getupvalref(L, fidx, n, 0)
            If ref <> 0 Then lua_upvalueid = MemGetLong(ref)
        Case LUA_VCCL                       ' C closure
            f = clCvalue(fi)
            If n >= 1 And n <= MemGetByte(f + CC_NUPVALUES) Then
                lua_upvalueid = f + CC_UPVALUE + (n - 1) * TV_SIZE
            End If
        Case LUA_VLCF, LUA_VLVBF
            lua_upvalueid = 0               ' light functions have no upvalues
    End Select
End Function

' lapi.c:1500  void lua_upvaluejoin (lua_State *L, int fidx1, int n1,
'                                    int fidx2, int n2)
Public Sub lua_upvaluejoin(ByVal L As Long, ByVal fidx1 As Long, ByVal n1 As Long, _
                           ByVal fidx2 As Long, ByVal n2 As Long)
    Dim f1 As Long
    Dim up1 As Long
    Dim up2 As Long
    f1 = 0
    up1 = getupvalref(L, fidx1, n1, VarPtr(f1))
    up2 = getupvalref(L, fidx2, n2, 0)
    If up1 = 0 Or up2 = 0 Then
        luaG_runerror L, "invalid upvalue index"
        Exit Sub
    End If
    MemPutLong up1, MemGetLong(up2)
End Sub

'--- cached C string constants returned to callers -------------------------------
Private Function mEmptyStringPtr() As Long
    If mEmptyStringCache = 0 Then mEmptyStringCache = AllocCStringA("")
    mEmptyStringPtr = mEmptyStringCache
End Function

Private Function mNoNamePtr() As Long
    If mNoNameCache = 0 Then mNoNameCache = AllocCStringA("(no name)")
    mNoNamePtr = mNoNameCache
End Function

' lapi.c:1509  int lua_watermark ()  (returns &WATERMARK)
Public Function lua_watermark() As Long
    If Not mWatermarkInit Then
        mWatermark(0) = &H42: mWatermark(1) = &H79: mWatermark(2) = &H20
        mWatermark(3) = &H45: mWatermark(4) = &H42: mWatermark(5) = &H41
        mWatermark(6) = &H72: mWatermark(7) = &H74: mWatermark(8) = &H53
        mWatermark(9) = &H6F: mWatermark(10) = &H66: mWatermark(11) = &H74
        mWatermark(12) = &H40: mWatermark(13) = 0
        mWatermarkInit = True
    End If
    lua_watermark = VarPtr(mWatermark(0))
End Function

'--- calls ---------------------------------------------------------------------

' lapi.c:1033  void lua_callk (lua_State *L, int nargs, int nresults,
'                          lua_KContext ctx, lua_KFunction k)
Public Sub lua_callk(ByVal L As Long, ByVal nargs As Long, ByVal nresults As Long, _
                     ByVal ctx As Long, ByVal k As Long)
    Dim func As Long
    Dim ci As Long
    func = MemGetLong(L + LS_TOP) - (nargs + 1) * SV_SIZE
    If k <> 0 And (MemGetLong(L + LS_NCCALLS) And &HFFFF0000) = 0 Then
        ci = MemGetLong(L + LS_CI)                 ' prepare continuation
        MemPutLong ci + CI_U_C_K, k
        MemPutLong ci + CI_U_C_CTX, ctx
        luaD_call L, func, nresults
    Else
        luaD_callnoyield L, func, nresults
    End If
    If nresults <= LUA_MULTRET Then
        If MemGetLong(MemGetLong(L + LS_CI) + CI_TOP) < MemGetLong(L + LS_TOP) Then
            MemPutLong MemGetLong(L + LS_CI) + CI_TOP, MemGetLong(L + LS_TOP)
        End If
    End If
End Sub

' lapi.c:1065  static void f_call (lua_State *L, void *ud)
Public Sub f_call(ByVal L As Long, ByVal ud As Long)
    Dim func As Long
    Dim nresults As Long
    func = MemGetLong(ud)
    nresults = MemGetLong(ud + 4)
    luaD_callnoyield L, func, nresults
End Sub

' lapi.c:1072  int lua_pcallk (lua_State *L, int nargs, int nresults, int errfunc,
'                           lua_KContext ctx, lua_KFunction k)
Public Function lua_pcallk(ByVal L As Long, ByVal nargs As Long, ByVal nresults As Long, _
                           ByVal errfunc As Long, ByVal ctx As Long, ByVal k As Long) As Long
    Dim func As Long
    Dim oldtop As Long
    Dim ef As Long
    Dim ud As Long
    Dim status As Long
    Dim ci As Long
    Dim cs As Long

    func = MemGetLong(L + LS_TOP) - (nargs + 1) * SV_SIZE
    If errfunc <> 0 Then
        ef = index2stack(L, errfunc) - MemGetLong(L + LS_STACK)
    Else
        ef = 0
    End If
    If k = 0 Or (MemGetLong(L + LS_NCCALLS) And &HFFFF0000) <> 0 Then
        ' no continuation or not yieldable: conventional protected call
        oldtop = func - MemGetLong(L + LS_STACK)
        ud = MemAlloc(8)
        If ud = 0 Then
            lua_pcallk = LUA_ERRMEM
            Exit Function
        End If
        MemPutLong ud, func
        MemPutLong ud + 4, nresults
        status = luaD_pcall(L, FnPtr(AddressOf f_call), ud, oldtop, ef)
        MemFree ud
        If status = LUA_OK And nresults <= LUA_MULTRET Then
            If MemGetLong(MemGetLong(L + LS_CI) + CI_TOP) < MemGetLong(L + LS_TOP) Then
                MemPutLong MemGetLong(L + LS_CI) + CI_TOP, MemGetLong(L + LS_TOP)
            End If
        End If
        lua_pcallk = status
        Exit Function
    End If
    ' prepare continuation (call is already protected by 'resume')
    ci = MemGetLong(L + LS_CI)
    MemPutLong ci + CI_U_C_K, k                   ' save continuation
    MemPutLong ci + CI_U_C_CTX, ctx               ' save context
    MemPutLong ci + CI_U2_FUNCIDX, func - MemGetLong(L + LS_STACK)
    MemPutLong ci + CI_U_C_OLD_ERRFUNC, MemGetLong(L + LS_ERRFUNC)
    MemPutLong L + LS_ERRFUNC, ef
    cs = MemGetUShort(ci + CI_CALLSTATUS)
    cs = (cs And Not CIST_OAH) Or (MemGetByte(L + LS_ALLOWHOOK) And 1)
    cs = cs Or CIST_YPCALL                    ' function can do error recovery
    MemPutUShort ci + CI_CALLSTATUS, cs
    luaD_call L, func, nresults               ' do the call
    ' (if it yields, this frame is unwound; finishCcall resumes it)
    cs = MemGetUShort(ci + CI_CALLSTATUS)
    cs = cs And Not CIST_YPCALL
    MemPutUShort ci + CI_CALLSTATUS, cs
    MemPutLong L + LS_ERRFUNC, MemGetLong(ci + CI_U_C_OLD_ERRFUNC)
    If nresults <= LUA_MULTRET Then
        If MemGetLong(MemGetLong(L + LS_CI) + CI_TOP) < MemGetLong(L + LS_TOP) Then
            MemPutLong MemGetLong(L + LS_CI) + CI_TOP, MemGetLong(L + LS_TOP)
        End If
    End If
    lua_pcallk = LUA_OK
End Function

' lapi.c:1153  int lua_status (lua_State *L)
Public Function lua_status(ByVal L As Long) As Long
    lua_status = MemGetByte(L + LS_STATUS)
End Function

' lapi.c:1266  int lua_error (lua_State *L)
Public Function lua_error(ByVal L As Long) As Long
    luaG_errormsg L
End Function

' lapi.c:1281  int lua_next (lua_State *L, int idx)
Public Function lua_next(ByVal L As Long, ByVal idx As Long) As Long
    Dim t As Long
    Dim h As Long
    t = index2value(L, idx)
    h = hvalue(t)
    If luaH_next(L, h, MemGetLong(L + LS_TOP) - SV_SIZE) Then
        apiIncrTop L
        lua_next = 1
    Else
        MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) - SV_SIZE
    End If
End Function

'--- length / concatenation / gc -----------------------------------------------

' lua_len from lapi.c:  Pushes #idx.
Public Sub lua_len(ByVal L As Long, ByVal idx As Long)
    luaV_objlen L, MemGetLong(L + LS_TOP), index2value(L, idx)
    apiIncrTop L
End Sub

' lua_concat from lapi.c:  Concatenates the top n values.
Public Sub lua_concat(ByVal L As Long, ByVal n As Long)
    Dim top As Long
    Dim pz As Long
    If n >= 2 Then
        luaV_concat L, n
    ElseIf n = 0 Then
        pz = AllocCStringA("")
        setsvalue L, MemGetLong(L + LS_TOP), luaS_newlstr(L, pz, 0)
        MemFree pz
        apiIncrTop L
    End If
    luaC_checkGC L
End Sub

' lapi.c:1161  int lua_gc (lua_State *L, int what, ...)
' Variadic options are passed through the optional arguments a1..a3.
Private Function gcTotalBytes(ByVal g As Long) As Long
    gcTotalBytes = MemGetLong(g + GS_TOTALBYTES) + MemGetLong(g + GS_GCDEBT)
End Function

Public Function lua_gc(ByVal L As Long, ByVal what As Long, _
                        Optional ByVal a1 As Long = 0, Optional ByVal a2 As Long = 0, _
                        Optional ByVal a3 As Long = 0) As Long
    Dim g As Long
    Dim res As Long
    Dim debt As Long
    Dim oldstp As Long
    Dim data As Long
    Dim minormul As Long
    Dim majormul As Long
    Dim pause As Long
    Dim stepmul As Long
    Dim stepsize As Long

    res = 0
    g = G_(L)
    If (MemGetByte(g + GS_GCSTP) And GCSTPGC) <> 0 Then
        lua_gc = -1                                ' all options invalid when stopped
        Exit Function
    End If
    Select Case what
        Case LUA_GCSTOP
            MemPutByte g + GS_GCSTP, GCSTPUSR     ' stopped by the user
        Case LUA_GCRESTART
            luaE_setdebt g, 0
            MemPutByte g + GS_GCSTP, 0
        Case LUA_GCCOLLECT
            luaC_fullgc L, 0
        Case LUA_GCCOUNT
            ' GC values are expressed in Kbytes: #bytes/2^10
            res = U32Shr(gcTotalBytes(g), 10)
        Case LUA_GCCOUNTB
            res = gcTotalBytes(g) And &H3FF
        Case LUA_GCSTEP
            data = a1
            debt = 1                               ' signal that it did a step
            oldstp = MemGetByte(g + GS_GCSTP)
            MemPutByte g + GS_GCSTP, 0             ' allow GC to run
            If data = 0 Then
                luaE_setdebt g, 0                  ' do a basic step
                luaC_step L
            Else                               ' add 'data' to total debt
                debt = MulW32(data, 1024) + MemGetLong(g + GS_GCDEBT)
                luaE_setdebt g, debt
                luaC_checkGC L
            End If
            MemPutByte g + GS_GCSTP, oldstp        ' restore previous state
            If debt > 0 And MemGetByte(g + GS_GCSTATE) = GCSpause Then res = 1
        Case LUA_GCSETPAUSE
            data = a1
            res = MemGetByte(g + GS_GCPAUSE) * 4
            MemPutByte g + GS_GCPAUSE, data \ 4
        Case LUA_GCSETSTEPMUL
            data = a1
            res = MemGetByte(g + GS_GCSTEPMUL) * 4
            MemPutByte g + GS_GCSTEPMUL, data \ 4
        Case LUA_GCISRUNNING
            If MemGetByte(g + GS_GCSTP) = 0 Then res = 1
        Case LUA_GCGEN
            minormul = a1
            majormul = a2
            If MemGetByte(g + GS_GCKIND) = KGC_GEN Or MemGetLong(g + GS_LASTATOMIC) <> 0 Then
                res = LUA_GCGEN
            Else
                res = LUA_GCINC
            End If
            If minormul <> 0 Then MemPutByte g + GS_GENMINORMUL, minormul
            If majormul <> 0 Then MemPutByte g + GS_GENMAJORMUL, majormul \ 4
            luaC_changemode L, KGC_GEN
        Case LUA_GCINC
            pause = a1
            stepmul = a2
            stepsize = a3
            If MemGetByte(g + GS_GCKIND) = KGC_GEN Or MemGetLong(g + GS_LASTATOMIC) <> 0 Then
                res = LUA_GCGEN
            Else
                res = LUA_GCINC
            End If
            If pause <> 0 Then MemPutByte g + GS_GCPAUSE, pause \ 4
            If stepmul <> 0 Then MemPutByte g + GS_GCSTEPMUL, stepmul \ 4
            If stepsize <> 0 Then MemPutByte g + GS_GCSTEPSIZE, stepsize
            luaC_changemode L, KGC_INC
        Case Else
            res = -1                               ' invalid option
    End Select
    lua_gc = res
End Function

' lapi.c:1115  int lua_load (lua_State *L, lua_Reader reader, void *data,
'                          const char *chunkname, const char *mode)
Public Function lua_load(ByVal L As Long, ByVal reader As Long, ByVal data As Long, _
                         ByVal chunkname As Long, ByVal mode As Long) As Long
    Dim z As Long
    Dim status As Long
    Dim cl As Long
    Dim uv As Long
    Dim nm As Long
    Dim freeName As Boolean

    If chunkname = 0 Then
        nm = AllocCStringA("?")
        freeName = True
    Else
        nm = chunkname
    End If
    z = MemAllocZero(Z_SIZE)
    luaZ_init L, z, reader, data
    status = luaD_protectedparser(L, z, nm, mode)
    MemFree z
    If freeName Then MemFree nm
    If status = LUA_OK Then
        cl = clLvalue(s2v(MemGetLong(L + LS_TOP) - SV_SIZE))
        If MemGetByte(cl + LC_NUPVALUES) >= 1 Then
            uv = MemGetLong(cl + LC_UPVALS)
            setobj L, MemGetLong(uv + UV_V), getGtable(L)
            luaC_barrier L, uv, MemGetLong(uv + UV_V)
        End If
    End If
    lua_load = status
End Function

' lapi.c:1138  int lua_dump (lua_State *L, lua_Writer writer, void *data,
'                          int strip)
Public Function lua_dump(ByVal L As Long, ByVal writer As Long, ByVal data As Long, _
                         ByVal strip As Long) As Long
    Dim o As Long
    Dim cl As Long
    o = s2v(MemGetLong(L + LS_TOP) - SV_SIZE)
    If ttisLclosure(o) Then
        cl = clLvalue(o)
        lua_dump = luaU_dump(L, MemGetLong(cl + LC_P), writer, data, strip)
    Else
        lua_dump = 1
    End If
End Function
