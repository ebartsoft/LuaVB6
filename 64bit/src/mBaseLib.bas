Attribute VB_Name = "mBaseLib"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\lbaselib.c (549 lines)
' Header : lualib.h
' Role   : Basic library (print, type, pairs, pcall, load, ...)
' Status : COMPLETE (verified by TestBase)
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'===============================================================================
Option Explicit

Private Declare Function GetStdHandle Lib "kernel32" (ByVal nStdHandle As Long) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As Long, ByVal lpBuffer As Long, _
        ByVal nNumberOfBytesToWrite As Long, ByVal lpNumberOfBytesWritten As Long, _
        ByVal lpOverlapped As Long) As Long

Private Const STD_OUTPUT_HANDLE As Long = -11
Private Const RESERVEDSLOT As Long = 5

'--- small helpers --------------------------------------------------------------

Private Function pushfail(ByVal L As Long) As Long
    lua_pushnil L
    pushfail = 1
End Function

Private Sub writeOut(ByVal p As Long, ByVal n As Long)
    Dim h As Long
    Dim wrote As Long
    If n <= 0 Then Exit Sub
    h = GetStdHandle(STD_OUTPUT_HANDLE)
    If h <> 0 And h <> -1 Then
        Call WriteFile(h, p, n, VarPtr(wrote), 0)
    End If
End Sub

'--- print / warn ---------------------------------------------------------------

' lbaselib.c:24  static int luaB_print (lua_State *L)
Private Function luaB_print(ByVal L As Long) As Long
    Dim n As Long
    Dim i As Long
    Dim ln As Long
    Dim s As Long
    n = lua_gettop(L)
    For i = 1 To n
        ln = 0
        s = luaL_tolstring(L, i, VarPtr(ln))
        If i > 1 Then writeOut AllocCStringA(Chr$(9)), 1
        writeOut s, ln
        lua_pop L, 1
    Next i
    writeOut AllocCStringA(Chr$(10)), 1
    luaB_print = 0
End Function

' lbaselib.c:45  static int luaB_warn (lua_State *L)
Private Function luaB_warn(ByVal L As Long) As Long
    Dim n As Long
    Dim i As Long
    n = lua_gettop(L)
    luaL_checkstring L, 1
    For i = 2 To n
        luaL_checkstring L, i
    Next i
    For i = 1 To n - 1
        lua_warning L, lua_tostring(L, i), 1
    Next i
    lua_warning L, lua_tostring(L, n), 0
    luaB_warn = 0
End Function

'--- tonumber -------------------------------------------------------------------

' #define SPACECHARS
Private Function isSpaceChar(ByVal c As Long) As Boolean
    isSpaceChar = (c = 32 Or c = 12 Or c = 10 Or c = 13 Or c = 9 Or c = 11)
End Function

' lbaselib.c:60  static const char *b_str2int (const char *s, int base,
'                                            lua_Integer *pn)
Private Function b_str2int(ByVal s As Long, ByVal base As Long, ByVal pn As Long) As Long
    Dim n As Currency
    Dim neg As Boolean
    Dim idx As Long
    Dim c As Long
    Dim digit As Long

    n = I64Zero()
    neg = False
    idx = 0
    c = MemGetByte(s + idx)
    Do While isSpaceChar(c)
        idx = idx + 1
        c = MemGetByte(s + idx)
    Loop
    If c = Asc("-") Then
        idx = idx + 1
        neg = True
        c = MemGetByte(s + idx)
    ElseIf c = Asc("+") Then
        idx = idx + 1
        c = MemGetByte(s + idx)
    End If
    If Not lislalnum(c) Then
        b_str2int = 0
        Exit Function
    End If
    Do
        If lisdigit(c) Then
            digit = c - Asc("0")
        Else
            If c >= Asc("a") And c <= Asc("z") Then c = c - 32
            digit = (c - Asc("A")) + 10
        End If
        If digit >= base Then
            b_str2int = 0
            Exit Function
        End If
        n = I64Add(I64Mul(n, I64FromLong(base)), I64FromLong(digit))
        idx = idx + 1
        c = MemGetByte(s + idx)
    Loop While lislalnum(c)
    Do While isSpaceChar(c)
        idx = idx + 1
        c = MemGetByte(s + idx)
    Loop
    If neg Then n = I64Neg(n)
    I64Store pn, n
    b_str2int = s + idx
End Function

' lbaselib.c:81  static int luaB_tonumber (lua_State *L)
Private Function luaB_tonumber(ByVal L As Long) As Long
    Dim ln As Long
    Dim s As Long
    Dim base As Long
    Dim n As Currency
    Dim p As Long

    If lua_isnoneornil(L, 2) <> 0 Then
        If lua_type(L, 1) = LUA_TNUMBER Then
            lua_settop L, 1
            luaB_tonumber = 1
            Exit Function
        End If
        ln = 0
        s = lua_tolstring(L, 1, VarPtr(ln))
        If s <> 0 Then
            If lua_stringtonumber(L, s) = ln + 1 Then
                luaB_tonumber = 1
                Exit Function
            End If
        End If
        luaL_checkany L, 1
    Else
        base = luaL_checkinteger(L, 2)
        luaL_checktype L, 1, LUA_TSTRING
        ln = 0
        s = lua_tolstring(L, 1, VarPtr(ln))
        luaL_argcheck L, (base >= 2 And base <= 36), 2, _
                       AllocCStringA("base out of range")
        p = b_str2int(s, base, VarPtr(n))
        If p = s + ln Then
            lua_pushinteger64 L, n
            luaB_tonumber = 1
            Exit Function
        End If
    End If
    luaB_tonumber = pushfail(L)
End Function

'--- error / metatables ---------------------------------------------------------

' lbaselib.c:114  static int luaB_error (lua_State *L)
Private Function luaB_error(ByVal L As Long) As Long
    Dim level As Long
    level = luaL_optinteger(L, 2, 1)
    lua_settop L, 1
    If lua_type(L, 1) = LUA_TSTRING And level > 0 Then
        luaL_where L, level
        lua_pushvalue L, 1
        lua_concat L, 2
    End If
    luaB_error = lua_error(L)
End Function

' lbaselib.c:126  static int luaB_getmetatable (lua_State *L)
Private Function luaB_getmetatable(ByVal L As Long) As Long
    Dim nm As Long
    luaL_checkany L, 1
    If lua_getmetatable(L, 1) = 0 Then
        lua_pushnil L
        luaB_getmetatable = 1
        Exit Function
    End If
    nm = AllocCStringA("__metatable")
    luaL_getmetafield L, 1, nm
    MemFree nm
    luaB_getmetatable = 1
End Function

' lbaselib.c:137  static int luaB_setmetatable (lua_State *L)
Private Function luaB_setmetatable(ByVal L As Long) As Long
    Dim t As Long
    Dim nm As Long
    t = lua_type(L, 2)
    luaL_checktype L, 1, LUA_TTABLE
    luaL_argexpected L, (t = LUA_TNIL Or t = LUA_TTABLE), 2, _
                     AllocCStringA("nil or table")
    nm = AllocCStringA("__metatable")
    If luaL_getmetafield(L, 1, nm) <> LUA_TNIL Then
        MemFree nm
        luaB_setmetatable = luaL_error(L, "cannot change a protected metatable")
        Exit Function
    End If
    MemFree nm
    lua_settop L, 2
    lua_setmetatable L, 1
    luaB_setmetatable = 1
End Function

' lbaselib.c:149  static int luaB_rawequal (lua_State *L)
Private Function luaB_rawequal(ByVal L As Long) As Long
    luaL_checkany L, 1
    luaL_checkany L, 2
    If lua_rawequal(L, 1, 2) <> 0 Then
        lua_pushboolean L, 1
    Else
        lua_pushboolean L, 0
    End If
    luaB_rawequal = 1
End Function

' lbaselib.c:157  static int luaB_rawlen (lua_State *L)
Private Function luaB_rawlen(ByVal L As Long) As Long
    Dim t As Long
    t = lua_type(L, 1)
    luaL_argexpected L, (t = LUA_TTABLE Or t = LUA_TSTRING), 1, _
                     AllocCStringA("table or string")
    lua_pushinteger L, lua_rawlen(L, 1)
    luaB_rawlen = 1
End Function

' lbaselib.c:166  static int luaB_rawget (lua_State *L)
Private Function luaB_rawget(ByVal L As Long) As Long
    luaL_checktype L, 1, LUA_TTABLE
    luaL_checkany L, 2
    lua_settop L, 2
    lua_rawget L, 1
    luaB_rawget = 1
End Function

' lbaselib.c:174  static int luaB_rawset (lua_State *L)
Private Function luaB_rawset(ByVal L As Long) As Long
    luaL_checktype L, 1, LUA_TTABLE
    luaL_checkany L, 2
    luaL_checkany L, 3
    lua_settop L, 3
    lua_rawset L, 1
    luaB_rawset = 1
End Function

'--- collectgarbage -------------------------------------------------------------

' lbaselib.c:184  static int pushmode (lua_State *L, int oldmode)
Private Function pushmode(ByVal L As Long, ByVal oldmode As Long) As Long
    If oldmode = -1 Then
        pushfail L
    ElseIf oldmode = LUA_GCINC Then
        lua_pushstring L, AllocCStringA("incremental")
    Else
        lua_pushstring L, AllocCStringA("generational")
    End If
    pushmode = 1
End Function

' lbaselib.c:199  static int luaB_collectgarbage (lua_State *L)
Private Function luaB_collectgarbage(ByVal L As Long) As Long
    Dim opts(0 To 10) As Long
    Dim optsnum(0 To 9) As Long
    Dim o As Long
    Dim k As Long
    Dim b As Long
    Dim res As Long
    Dim p As Long

    opts(0) = AllocCStringA("stop")
    opts(1) = AllocCStringA("restart")
    opts(2) = AllocCStringA("collect")
    opts(3) = AllocCStringA("count")
    opts(4) = AllocCStringA("step")
    opts(5) = AllocCStringA("setpause")
    opts(6) = AllocCStringA("setstepmul")
    opts(7) = AllocCStringA("isrunning")
    opts(8) = AllocCStringA("generational")
    opts(9) = AllocCStringA("incremental")
    opts(10) = 0
    optsnum(0) = LUA_GCSTOP
    optsnum(1) = LUA_GCRESTART
    optsnum(2) = LUA_GCCOLLECT
    optsnum(3) = LUA_GCCOUNT
    optsnum(4) = LUA_GCSTEP
    optsnum(5) = LUA_GCSETPAUSE
    optsnum(6) = LUA_GCSETSTEPMUL
    optsnum(7) = LUA_GCISRUNNING
    optsnum(8) = LUA_GCGEN
    optsnum(9) = LUA_GCINC

    o = optsnum(luaL_checkoption(L, 1, AllocCStringA("collect"), VarPtr(opts(0))))
    Select Case o
        Case LUA_GCCOUNT
            k = lua_gc(L, o)
            b = lua_gc(L, LUA_GCCOUNTB)
            lua_pushnumber L, CDbl(k) + CDbl(b) / 1024#
            luaB_collectgarbage = 1
        Case LUA_GCSTEP
            k = luaL_optinteger(L, 2, 0)
            res = lua_gc(L, o, k)
            lua_pushboolean L, res
            luaB_collectgarbage = 1
        Case LUA_GCSETPAUSE, LUA_GCSETSTEPMUL
            p = luaL_optinteger(L, 2, 0)
            res = lua_gc(L, o, p)
            lua_pushinteger L, res
            luaB_collectgarbage = 1
        Case LUA_GCISRUNNING
            res = lua_gc(L, o)
            lua_pushboolean L, res
            luaB_collectgarbage = 1
        Case LUA_GCGEN
            luaB_collectgarbage = pushmode(L, lua_gc(L, o, luaL_optinteger(L, 2, 0), _
                                                     luaL_optinteger(L, 3, 0)))
        Case LUA_GCINC
            luaB_collectgarbage = pushmode(L, lua_gc(L, o, luaL_optinteger(L, 2, 0), _
                                                     luaL_optinteger(L, 3, 0), _
                                                     luaL_optinteger(L, 4, 0)))
        Case Else
            res = lua_gc(L, o)
            lua_pushinteger L, res
            luaB_collectgarbage = 1
    End Select
    For k = 0 To 9
        MemFree opts(k)
    Next k
    If luaB_collectgarbage = 0 Then luaB_collectgarbage = pushfail(L)
End Function

'--- type / next / pairs / ipairs ----------------------------------------------

' lbaselib.c:259  static int luaB_type (lua_State *L)
Private Function luaB_type(ByVal L As Long) As Long
    Dim t As Long
    t = lua_type(L, 1)
    luaL_argcheck L, (t <> LUA_TNONE), 1, AllocCStringA("value expected")
    lua_pushstring L, lua_typename(L, t)
    luaB_type = 1
End Function

' lbaselib.c:267  static int luaB_next (lua_State *L)
Private Function luaB_next(ByVal L As Long) As Long
    luaL_checktype L, 1, LUA_TTABLE
    lua_settop L, 2
    If lua_next(L, 1) <> 0 Then
        luaB_next = 2
    Else
        lua_pushnil L
        luaB_next = 1
    End If
End Function

' lbaselib.c:284  static int luaB_pairs (lua_State *L)
Private Function luaB_pairs(ByVal L As Long) As Long
    Dim nm As Long
    luaL_checkany L, 1
    nm = AllocCStringA("__pairs")
    If luaL_getmetafield(L, 1, nm) = LUA_TNIL Then
        lua_pushcfunction L, FnPtr(AddressOf luaB_next)
        lua_pushvalue L, 1
        lua_pushnil L
    Else
        lua_pushvalue L, 1
        lua_callk L, 1, 3, 0, 0
    End If
    MemFree nm
    luaB_pairs = 3
End Function

' lbaselib.c:302  static int ipairsaux (lua_State *L)
Private Function ipairsaux(ByVal L As Long) As Long
    Dim i As Currency
    i = luaL_checkinteger64(L, 2)
    i = I64Add(i, I64One())
    lua_pushinteger64 L, i
    If lua_geti64(L, 1, i) = LUA_TNIL Then
        ipairsaux = 1
    Else
        ipairsaux = 2
    End If
End Function

' lbaselib.c:314  static int luaB_ipairs (lua_State *L)
Private Function luaB_ipairs(ByVal L As Long) As Long
    luaL_checkany L, 1
    lua_pushcfunction L, FnPtr(AddressOf ipairsaux)
    lua_pushvalue L, 1
    lua_pushinteger L, 0
    luaB_ipairs = 3
End Function

'--- load -----------------------------------------------------------------------

' lbaselib.c:323  static int load_aux (lua_State *L, int status, int envidx)
Private Function load_aux(ByVal L As Long, ByVal status As Long, ByVal envidx As Long) As Long
    Dim nm As Long
    If status = LUA_OK Then
        If envidx <> 0 Then
            lua_pushvalue L, envidx
            nm = lua_setupvalue(L, -2, 1)
            If nm = 0 Then lua_pop L, 1
        End If
        load_aux = 1
    Else
        lua_pushnil L
        lua_insert L, -2
        load_aux = 2
    End If
End Function

' lbaselib.c:340  static int luaB_loadfile (lua_State *L)
Private Function luaB_loadfile(ByVal L As Long) As Long
    Dim fname As Long
    Dim mode As Long
    Dim envidx As Long
    Dim status As Long
    fname = luaL_optstring(L, 1, 0)
    mode = luaL_optstring(L, 2, 0)
    If lua_isnone(L, 3) = 0 Then envidx = 3 Else envidx = 0
    status = luaL_loadfilex(L, fname, mode)
    luaB_loadfile = load_aux(L, status, envidx)
End Function

' lbaselib.c:370  static const char *generic_reader (lua_State *L, void *ud,
'                                                  size_t *size)
Private Function generic_reader(ByVal L As Long, ByVal ud As Long, _
                                ByVal sizePtr As Long) As Long
    Dim ln As Long
    Dim s As Long
    luaL_checkstack L, 2, AllocCStringA("too many nested functions")
    lua_pushvalue L, 1
    lua_call L, 0, 1
    If lua_isnil(L, -1) <> 0 Then
        lua_pop L, 1
        MemPutLong sizePtr, 0
        generic_reader = 0
        Exit Function
    End If
    If lua_isstring(L, -1) = 0 Then
        luaL_error L, "reader function must return a string"
    End If
    lua_replace L, RESERVEDSLOT
    ln = 0
    generic_reader = lua_tolstring(L, RESERVEDSLOT, VarPtr(ln))
    MemPutLong sizePtr, ln
End Function

' lbaselib.c:387  static int luaB_load (lua_State *L)
Private Function luaB_load(ByVal L As Long) As Long
    Dim status As Long
    Dim ln As Long
    Dim s As Long
    Dim mode As Long
    Dim envidx As Long
    Dim chunkname As Long

    ln = 0
    s = lua_tolstring(L, 1, VarPtr(ln))
    mode = luaL_optstring(L, 3, AllocCStringA("bt"))
    If lua_isnone(L, 4) = 0 Then envidx = 4 Else envidx = 0
    If s <> 0 Then
        chunkname = luaL_optstring(L, 2, s)
        status = luaL_loadbufferx(L, s, ln, chunkname, mode)
    Else
        chunkname = luaL_optstring(L, 2, AllocCStringA("=(load)"))
        luaL_checktype L, 1, LUA_TFUNCTION
        lua_settop L, RESERVEDSLOT
        status = lua_load(L, FnPtr(AddressOf generic_reader), 0, chunkname, mode)
    End If
    luaB_load = load_aux(L, status, envidx)
End Function

' lbaselib.c:415  static int luaB_dofile (lua_State *L)
Private Function luaB_dofile(ByVal L As Long) As Long
    Dim fname As Long
    fname = luaL_optstring(L, 1, 0)
    lua_settop L, 1
    If luaL_loadfile(L, fname) <> LUA_OK Then
        luaB_dofile = lua_error(L)
        Exit Function
    End If
    lua_callk L, 0, LUA_MULTRET, 0, 0
    luaB_dofile = lua_gettop(L) - 1
End Function

'--- assert / select / pcall ----------------------------------------------------

' lbaselib.c:425  static int luaB_assert (lua_State *L)
Private Function luaB_assert(ByVal L As Long) As Long
    If lua_toboolean(L, 1) <> 0 Then
        luaB_assert = lua_gettop(L)
        Exit Function
    End If
    luaL_checkany L, 1
    lua_remove L, 1
    lua_pushstring L, AllocCStringA("assertion failed!")
    lua_settop L, 1
    luaB_assert = luaB_error(L)
End Function

' lbaselib.c:438  static int luaB_select (lua_State *L)
Private Function luaB_select(ByVal L As Long) As Long
    Dim n As Long
    Dim i As Currency
    Dim s As Long
    n = lua_gettop(L)
    If lua_type(L, 1) = LUA_TSTRING Then
        s = lua_tostring(L, 1)
        If MemGetByte(s) = Asc("#") Then
            lua_pushinteger L, n - 1
            luaB_select = 1
            Exit Function
        End If
    End If
    i = luaL_checkinteger64(L, 1)
    If I64IsNeg(i) Then
        i = I64Add(I64FromLong(n), i)
    ElseIf I64Cmp(i, I64FromLong(n)) > 0 Then
        i = I64FromLong(n)
    End If
    luaL_argcheck L, (Not I64IsNeg(i) And Not I64IsZero(i)), 1, AllocCStringA("index out of range")
    luaB_select = n - I64Lo(i)
End Function

' lbaselib.c:461  static int finishpcall (lua_State *L, int status, lua_KContext extra)
Private Function finishpcall(ByVal L As Long, ByVal status As Long, ByVal extra As Long) As Long
    If status <> LUA_OK And status <> LUA_YIELD Then
        lua_pushboolean L, 0
        lua_pushvalue L, -2
        finishpcall = 2
    Else
        finishpcall = lua_gettop(L) - extra
    End If
End Function

' lbaselib.c:472  static int luaB_pcall (lua_State *L)
Private Function luaB_pcall(ByVal L As Long) As Long
    Dim status As Long
    luaL_checkany L, 1
    lua_pushboolean L, 1
    lua_insert L, 1
    status = lua_pcallk(L, lua_gettop(L) - 2, LUA_MULTRET, 0, 0, _
                        FnPtr(AddressOf finishpcall))
    luaB_pcall = finishpcall(L, status, 0)
End Function

' lbaselib.c:487  static int luaB_xpcall (lua_State *L)
Private Function luaB_xpcall(ByVal L As Long) As Long
    Dim status As Long
    Dim n As Long
    n = lua_gettop(L)
    luaL_checktype L, 2, LUA_TFUNCTION
    lua_pushboolean L, 1
    lua_pushvalue L, 1
    lua_rotate L, 3, 2
    status = lua_pcallk(L, n - 2, LUA_MULTRET, 2, 2, _
                        FnPtr(AddressOf finishpcall))
    luaB_xpcall = finishpcall(L, status, 2)
End Function

' lbaselib.c:499  static int luaB_tostring (lua_State *L)
Private Function luaB_tostring(ByVal L As Long) As Long
    luaL_checkany L, 1
    luaL_tolstring L, 1, 0
    luaB_tostring = 1
End Function

'--- library registration -------------------------------------------------------

' lbaselib.c:537  LUAMOD_API int luaopen_base (lua_State *L)
Public Function luaopen_base(ByVal L As Long) As Long
    Dim regs(0 To 51) As Long
    Dim i As Long

    regs(0) = AllocCStringA("assert"): regs(1) = FnPtr(AddressOf luaB_assert)
    regs(2) = AllocCStringA("collectgarbage"): regs(3) = FnPtr(AddressOf luaB_collectgarbage)
    regs(4) = AllocCStringA("dofile"): regs(5) = FnPtr(AddressOf luaB_dofile)
    regs(6) = AllocCStringA("error"): regs(7) = FnPtr(AddressOf luaB_error)
    regs(8) = AllocCStringA("getmetatable"): regs(9) = FnPtr(AddressOf luaB_getmetatable)
    regs(10) = AllocCStringA("ipairs"): regs(11) = FnPtr(AddressOf luaB_ipairs)
    regs(12) = AllocCStringA("loadfile"): regs(13) = FnPtr(AddressOf luaB_loadfile)
    regs(14) = AllocCStringA("load"): regs(15) = FnPtr(AddressOf luaB_load)
    regs(16) = AllocCStringA("next"): regs(17) = FnPtr(AddressOf luaB_next)
    regs(18) = AllocCStringA("pairs"): regs(19) = FnPtr(AddressOf luaB_pairs)
    regs(20) = AllocCStringA("pcall"): regs(21) = FnPtr(AddressOf luaB_pcall)
    regs(22) = AllocCStringA("print"): regs(23) = FnPtr(AddressOf luaB_print)
    regs(24) = AllocCStringA("warn"): regs(25) = FnPtr(AddressOf luaB_warn)
    regs(26) = AllocCStringA("rawequal"): regs(27) = FnPtr(AddressOf luaB_rawequal)
    regs(28) = AllocCStringA("rawlen"): regs(29) = FnPtr(AddressOf luaB_rawlen)
    regs(30) = AllocCStringA("rawget"): regs(31) = FnPtr(AddressOf luaB_rawget)
    regs(32) = AllocCStringA("rawset"): regs(33) = FnPtr(AddressOf luaB_rawset)
    regs(34) = AllocCStringA("select"): regs(35) = FnPtr(AddressOf luaB_select)
    regs(36) = AllocCStringA("setmetatable"): regs(37) = FnPtr(AddressOf luaB_setmetatable)
    regs(38) = AllocCStringA("tonumber"): regs(39) = FnPtr(AddressOf luaB_tonumber)
    regs(40) = AllocCStringA("tostring"): regs(41) = FnPtr(AddressOf luaB_tostring)
    regs(42) = AllocCStringA("type"): regs(43) = FnPtr(AddressOf luaB_type)
    regs(44) = AllocCStringA("xpcall"): regs(45) = FnPtr(AddressOf luaB_xpcall)
    regs(46) = AllocCStringA("_G"): regs(47) = 0
    regs(48) = AllocCStringA("_VERSION"): regs(49) = 0
    regs(50) = 0: regs(51) = 0

    lua_pushglobaltable L
    luaL_setfuncs L, VarPtr(regs(0)), 0
    For i = 0 To 49 Step 2
        If regs(i) <> 0 Then MemFree regs(i)
    Next i

    lua_pushvalue L, -1
    lua_setfield L, -2, AllocCStringA("_G")
    lua_pushstring L, AllocCStringA(LUA_VERSION)
    lua_setfield L, -2, AllocCStringA("_VERSION")
    luaopen_base = 1
End Function
