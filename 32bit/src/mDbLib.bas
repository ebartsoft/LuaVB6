Attribute VB_Name = "mDbLib"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\ldblib.c (483 lines)
' Header : lualib.h
' Role   : Debug library (getinfo, sethook, getlocal, traceback, ...)
' Status : COMPLETE (verified by TestDbLib)
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'
' Hooks: the VM does not yet execute trap dispatch (luaD_hookcall/luaG_traceexec
' are not translated), so registered hooks are stored but never fired. The
' set/get path and the hook table are translated faithfully.
'
' Function checklist (source line, C name):
'   [x]   35  checkstack
'   [x]   41  db_getregistry
'   [x]   47  db_getmetatable
'   [x]   56  db_setmetatable
'   [x]   65  db_getuservalue
'   [x]   77  db_setuservalue
'   [x]   94  getthread
'   [x]  111  settabss
'   [x]  116  settabsi
'   [x]  121  settabsb
'   [x]  134  treatstackoption
'   [x]  149  db_getinfo
'   [x]  203  db_getlocal
'   [x]  234  db_setlocal
'   [x]  258  auxupvalue
'   [x]  270  db_getupvalue
'   [x]  275  db_setupvalue
'   [x]  285  checkupval
'   [x]  298  db_upvalueid
'   [x]  308  db_upvaluejoin
'   [x]  323  hookf
'   [x]  342  makemask
'   [x]  355  unmakemask
'   [x]  365  db_sethook
'   [x]  395  db_gethook
'   [x]  420  db_debug
'   [x]  435  db_traceback
'   [x]  449  db_setcstacklimit
'   [x]  479  luaopen_debug
'===============================================================================
Option Explicit

Private Const HOOKKEY As String = "_HOOKKEY"
Private Const LIB_FAIL As String = "open"

Private Const LUA_MASKCALL As Long = 1
Private Const LUA_MASKRET As Long = 2
Private Const LUA_MASKLINE As Long = 4
Private Const LUA_MASKCOUNT As Long = 8

'--- cached C-string literals ---------------------------------------------------
Private mHookKey As Long
Private mModeKey As Long
Private mKKey As Long
Private mNilOrTable As Long
Private mInvalidOptionGt As Long
Private mInvalidOption As Long
Private mExternalHook As Long
Private mDebugPrompt As Long
Private mDebugChunk As Long
Private mHookNames(0 To 4) As Long

Private Function DbCached(ByRef slot As Long, ByVal s As String) As Long
    If slot = 0 Then slot = AllocCStringA(s)
    DbCached = slot
End Function

Private Sub InitHookNames()
    If mHookNames(0) = 0 Then
        mHookNames(0) = AllocCStringA("call")
        mHookNames(1) = AllocCStringA("return")
        mHookNames(2) = AllocCStringA("line")
        mHookNames(3) = AllocCStringA("count")
        mHookNames(4) = AllocCStringA("tail call")
    End If
End Sub

' ldblib.c:35  static void checkstack (lua_State *L, lua_State *L1, int n)
Private Sub checkstack(ByVal L As Long, ByVal L1 As Long, ByVal n As Long)
    If L <> L1 Then
        If lua_checkstack(L1, n) = 0 Then
            luaL_error L, "stack overflow"
        End If
    End If
End Sub

' ldblib.c:41  static int db_getregistry (lua_State *L)
Private Function db_getregistry(ByVal L As Long) As Long
    lua_pushvalue L, LUA_REGISTRYINDEX
    db_getregistry = 1
End Function

' ldblib.c:47  static int db_getmetatable (lua_State *L)
Private Function db_getmetatable(ByVal L As Long) As Long
    luaL_checkany L, 1
    If lua_getmetatable(L, 1) = 0 Then lua_pushnil L
    db_getmetatable = 1
End Function

' ldblib.c:56  static int db_setmetatable (lua_State *L)
Private Function db_setmetatable(ByVal L As Long) As Long
    Dim t As Long
    Dim msgP As Long
    t = lua_type(L, 2)
    msgP = AllocCStringA("nil or table")
    luaL_argexpected L, (t = LUA_TNIL Or t = LUA_TTABLE), 2, msgP
    MemFree msgP
    lua_settop L, 2
    lua_setmetatable L, 1
    db_setmetatable = 1
End Function

' ldblib.c:65  static int db_getuservalue (lua_State *L)
Private Function db_getuservalue(ByVal L As Long) As Long
    Dim n As Long
    n = luaL_optinteger(L, 2, 1)
    If lua_type(L, 1) <> LUA_TUSERDATA Then
        lua_pushnil L
    ElseIf lua_getiuservalue(L, 1, n) <> LUA_TNONE Then
        lua_pushboolean L, 1
        db_getuservalue = 2
        Exit Function
    End If
    db_getuservalue = 1
End Function

' ldblib.c:77  static int db_setuservalue (lua_State *L)
Private Function db_setuservalue(ByVal L As Long) As Long
    Dim n As Long
    n = luaL_optinteger(L, 3, 1)
    luaL_checktype L, 1, LUA_TUSERDATA
    luaL_checkany L, 2
    lua_settop L, 2
    If lua_setiuservalue(L, 1, n) = 0 Then lua_pushnil L
    db_setuservalue = 1
End Function

' ldblib.c:94  static lua_State *getthread (lua_State *L, int *arg)
Private Function getthread(ByVal L As Long, ByVal argPtr As Long) As Long
    If lua_isthread(L, 1) <> 0 Then
        MemPutLong argPtr, 1
        getthread = lua_tothread(L, 1)
    Else
        MemPutLong argPtr, 0
        getthread = L
    End If
End Function

' ldblib.c:111  static void settabss (lua_State *L, const char *k, const char *v)
Private Sub settabss(ByVal L As Long, ByVal k As String, ByVal vP As Long)
    Dim kp As Long
    kp = AllocCStringA(k)
    lua_pushstring L, vP
    lua_setfield L, -2, kp
    MemFree kp
End Sub

' ldblib.c:116  static void settabsi (lua_State *L, const char *k, int v)
Private Sub settabsi(ByVal L As Long, ByVal k As String, ByVal v As Long)
    Dim kp As Long
    kp = AllocCStringA(k)
    lua_pushinteger L, v
    lua_setfield L, -2, kp
    MemFree kp
End Sub

' ldblib.c:121  static void settabsb (lua_State *L, const char *k, int v)
Private Sub settabsb(ByVal L As Long, ByVal k As String, ByVal v As Long)
    Dim kp As Long
    kp = AllocCStringA(k)
    lua_pushboolean L, v
    lua_setfield L, -2, kp
    MemFree kp
End Sub

' ldblib.c:134  static void treatstackoption (lua_State *L, lua_State *L1,
'                                             const char *fname)
Private Sub treatstackoption(ByVal L As Long, ByVal L1 As Long, ByVal fname As String)
    Dim fp As Long
    If L = L1 Then
        lua_rotate L, -2, 1                        ' exchange object and table
    Else
        lua_xmove L1, L, 1                         ' move object to main stack
    End If
    fp = AllocCStringA(fname)
    lua_setfield L, -2, fp
    MemFree fp
End Sub

' ldblib.c:149  static int db_getinfo (lua_State *L)
Private Function db_getinfo(ByVal L As Long) As Long
    Dim ar As Long
    Dim arg As Long
    Dim L1 As Long
    Dim optP As Long
    Dim options As String
    Dim optGtP As Long
    Dim fnameP As Long
    Dim defaultP As Long

    ar = MemAllocZero(DB_SIZE)
    arg = 0
    L1 = getthread(L, VarPtr(arg))
    defaultP = AllocCStringA("flnSrtu")
    optP = luaL_optstring(L, arg + 2, defaultP)
    MemFree defaultP
    options = CStringA(optP)
    checkstack L, L1, 3
    optGtP = AllocCStringA("invalid option '>'")
    luaL_argcheck L, Left$(options, 1) <> ">", arg + 2, optGtP
    MemFree optGtP

    If lua_isfunction(L, arg + 1) <> 0 Then       ' info about a function?
        Call luaO_pushfstring1(L, ">%s", options) ' add '>' to options
        options = ">" & options
        lua_pushvalue L, arg + 1
        lua_xmove L, L1, 1
    Else                                          ' stack level
        If lua_getstack(L1, luaL_checkinteger(L, arg + 1), ar) = 0 Then
            MemFree ar
            lua_pushnil L
            db_getinfo = 1
            Exit Function
        End If
    End If

    If lua_getinfo(L1, options, ar) = 0 Then
        MemFree ar
        fnameP = AllocCStringA("invalid option")
        db_getinfo = luaL_argerror(L, arg + 2, fnameP)
        MemFree fnameP
        Exit Function
    End If

    lua_newtable L                                ' table to collect results
    If InStr(options, "S") > 0 Then
        lua_pushlstring L, MemGetLong(ar + DB_SOURCE), MemGetLong(ar + DB_SRCLEN)
        fnameP = AllocCStringA("source")
        lua_setfield L, -2, fnameP
        MemFree fnameP
        settabss L, "short_src", ar + DB_SHORT_SRC
        settabsi L, "linedefined", MemGetLong(ar + DB_LINEDEFINED)
        settabsi L, "lastlinedefined", MemGetLong(ar + DB_LASTLINEDEFINED)
        settabss L, "what", MemGetLong(ar + DB_WHAT)
    End If
    If InStr(options, "l") > 0 Then settabsi L, "currentline", MemGetLong(ar + DB_CURRENTLINE)
    If InStr(options, "u") > 0 Then
        settabsi L, "nups", MemGetByte(ar + DB_NUPS)
        settabsi L, "nparams", MemGetByte(ar + DB_NPARAMS)
        settabsb L, "isvararg", MemGetByte(ar + DB_ISVARARG)
    End If
    If InStr(options, "n") > 0 Then
        settabss L, "name", MemGetLong(ar + DB_NAME)
        settabss L, "namewhat", MemGetLong(ar + DB_NAMEWHAT)
    End If
    If InStr(options, "r") > 0 Then
        settabsi L, "ftransfer", MemGetShort(ar + DB_FTRANSFER)
        settabsi L, "ntransfer", MemGetShort(ar + DB_NTRANSFER)
    End If
    If InStr(options, "t") > 0 Then settabsb L, "istailcall", MemGetByte(ar + DB_ISTAILCALL)
    If InStr(options, "L") > 0 Then treatstackoption L, L1, "activelines"
    If InStr(options, "f") > 0 Then treatstackoption L, L1, "func"
    MemFree ar
    db_getinfo = 1
End Function

' ldblib.c:203  static int db_getlocal (lua_State *L)
Private Function db_getlocal(ByVal L As Long) As Long
    Dim arg As Long
    Dim L1 As Long
    Dim nvar As Long
    Dim ar As Long
    Dim nameP As Long
    Dim level As Long
    Dim levMsgP As Long

    L1 = getthread(L, VarPtr(arg))
    nvar = luaL_checkinteger(L, arg + 2)
    If lua_isfunction(L, arg + 1) <> 0 Then       ' function argument?
        lua_pushvalue L, arg + 1
        nameP = lua_getlocal(L, 0, nvar)
        lua_pushstring L, nameP
        db_getlocal = 1
        Exit Function
    End If
    ar = MemAllocZero(DB_SIZE)
    level = luaL_checkinteger(L, arg + 1)
    If lua_getstack(L1, level, ar) = 0 Then
        MemFree ar
        levMsgP = AllocCStringA("level out of range")
        db_getlocal = luaL_argerror(L, arg + 1, levMsgP)
        MemFree levMsgP
        Exit Function
    End If
    checkstack L, L1, 1
    nameP = lua_getlocal(L1, ar, nvar)
    MemFree ar
    If nameP <> 0 Then
        lua_xmove L1, L, 1                        ' move local value
        lua_pushstring L, nameP
        lua_rotate L, -2, 1                       ' re-order
        db_getlocal = 2
    Else
        lua_pushnil L
        db_getlocal = 1
    End If
End Function

' ldblib.c:234  static int db_setlocal (lua_State *L)
Private Function db_setlocal(ByVal L As Long) As Long
    Dim arg As Long
    Dim L1 As Long
    Dim ar As Long
    Dim level As Long
    Dim nvar As Long
    Dim nameP As Long
    Dim levMsgP As Long

    arg = 0
    L1 = getthread(L, VarPtr(arg))
    ar = MemAllocZero(DB_SIZE)
    level = luaL_checkinteger(L, arg + 1)
    nvar = luaL_checkinteger(L, arg + 2)
    If lua_getstack(L1, level, ar) = 0 Then
        MemFree ar
        levMsgP = AllocCStringA("level out of range")
        db_setlocal = luaL_argerror(L, arg + 1, levMsgP)
        MemFree levMsgP
        Exit Function
    End If
    luaL_checkany L, arg + 3
    lua_settop L, arg + 3
    checkstack L, L1, 1
    lua_xmove L, L1, 1
    nameP = lua_setlocal(L1, ar, nvar)
    MemFree ar
    If nameP = 0 Then lua_pop L1, 1               ' pop value if not popped
    lua_pushstring L, nameP
    db_setlocal = 1
End Function

' ldblib.c:258  static int auxupvalue (lua_State *L, int get)
Private Function auxupvalue(ByVal L As Long, ByVal getIt As Boolean) As Long
    Dim nameP As Long
    Dim n As Long
    n = luaL_checkinteger(L, 2)
    luaL_checktype L, 1, LUA_TFUNCTION
    If getIt Then
        nameP = lua_getupvalue(L, 1, n)
    Else
        nameP = lua_setupvalue(L, 1, n)
    End If
    If nameP = 0 Then
        auxupvalue = 0
        Exit Function
    End If
    lua_pushstring L, nameP
    If getIt Then
        lua_insert L, -2
    Else
        lua_insert L, -1                           ' no-op
    End If
    If getIt Then
        auxupvalue = 2
    Else
        auxupvalue = 1
    End If
End Function

' ldblib.c:270  static int db_getupvalue (lua_State *L)
Private Function db_getupvalue(ByVal L As Long) As Long
    db_getupvalue = auxupvalue(L, True)
End Function

' ldblib.c:275  static int db_setupvalue (lua_State *L)
Private Function db_setupvalue(ByVal L As Long) As Long
    luaL_checkany L, 3
    db_setupvalue = auxupvalue(L, False)
End Function

' ldblib.c:285  static void *checkupval (lua_State *L, int argf, int argnup,
'                                          int *pnup)
Private Function checkupval(ByVal L As Long, ByVal argf As Long, _
                            ByVal argnup As Long, ByVal pnup As Long) As Long
    Dim id As Long
    Dim nup As Long
    Dim msgP As Long

    nup = luaL_checkinteger(L, argnup)
    luaL_checktype L, argf, LUA_TFUNCTION
    id = lua_upvalueid(L, argf, nup)
    If pnup <> 0 Then
        msgP = AllocCStringA("invalid upvalue index")
        luaL_argcheck L, (id <> 0), argnup, msgP
        MemFree msgP
        MemPutLong pnup, nup
    End If
    checkupval = id
End Function

' ldblib.c:298  static int db_upvalueid (lua_State *L)
Private Function db_upvalueid(ByVal L As Long) As Long
    Dim id As Long
    id = checkupval(L, 1, 2, 0)
    If id <> 0 Then
        lua_pushlightuserdata L, id
    Else
        lua_pushnil L
    End If
    db_upvalueid = 1
End Function

' ldblib.c:308  static int db_upvaluejoin (lua_State *L)
Private Function db_upvaluejoin(ByVal L As Long) As Long
    Dim n1 As Long
    Dim n2 As Long
    Dim msgP As Long

    n1 = 0
    n2 = 0
    checkupval L, 1, 2, VarPtr(n1)
    checkupval L, 3, 4, VarPtr(n2)
    msgP = AllocCStringA("Lua function expected")
    luaL_argcheck L, lua_iscfunction(L, 1) = 0, 1, msgP
    luaL_argcheck L, lua_iscfunction(L, 3) = 0, 3, msgP
    MemFree msgP
    lua_upvaluejoin L, 1, n1, 3, n2
    db_upvaluejoin = 0
End Function

' ldblib.c:323  static void hookf (lua_State *L, lua_Debug *ar)
Private Sub hookf(ByVal L As Long, ByVal ar As Long)
    Dim ev As Long
    InitHookNames
    lua_getfield L, LUA_REGISTRYINDEX, DbCached(mHookKey, HOOKKEY)
    lua_pushthread L
    If lua_rawget(L, -2) = LUA_TFUNCTION Then     ' is there a hook function?
        ev = MemGetLong(ar + DB_EVENT)
        If ev < 0 Or ev > 4 Then ev = 0
        lua_pushstring L, mHookNames(ev)           ' push event name
        If MemGetLong(ar + DB_CURRENTLINE) >= 0 Then
            lua_pushinteger L, MemGetLong(ar + DB_CURRENTLINE)
        Else
            lua_pushnil L
        End If
        lua_getinfo L, "lS", ar
        lua_call L, 2, 0                           ' call hook function
    End If
End Sub

' ldblib.c:342  static int makemask (const char *smask, int count)
Private Function makemask(ByVal smaskP As Long, ByVal count As Long) As Long
    Dim mask As Long
    If crt_strchr(smaskP, Asc("c")) <> 0 Then mask = mask Or LUA_MASKCALL
    If crt_strchr(smaskP, Asc("r")) <> 0 Then mask = mask Or LUA_MASKRET
    If crt_strchr(smaskP, Asc("l")) <> 0 Then mask = mask Or LUA_MASKLINE
    If count > 0 Then mask = mask Or LUA_MASKCOUNT
    makemask = mask
End Function

' ldblib.c:355  static char *unmakemask (int mask, char *smask)
Private Function unmakemask(ByVal mask As Long) As String
    Dim smask As String
    If (mask And LUA_MASKCALL) <> 0 Then smask = smask & "c"
    If (mask And LUA_MASKRET) <> 0 Then smask = smask & "r"
    If (mask And LUA_MASKLINE) <> 0 Then smask = smask & "l"
    unmakemask = smask
End Function

' ldblib.c:365  static int db_sethook (lua_State *L)
Private Function db_sethook(ByVal L As Long) As Long
    Dim arg As Long
    Dim mask As Long
    Dim count As Long
    Dim func As Long
    Dim L1 As Long
    Dim smaskP As Long
    Dim funcP As Long
    Dim created As Long

    arg = 0
    L1 = getthread(L, VarPtr(arg))
    If lua_isnoneornil(L, arg + 1) <> 0 Then      ' no hook?
        lua_settop L, arg + 1
        func = 0
        mask = 0
        count = 0
    Else
        smaskP = luaL_checkstring(L, arg + 2)
        luaL_checktype L, arg + 1, LUA_TFUNCTION
        count = luaL_optinteger(L, arg + 3, 0)
        func = FnPtr(AddressOf hookf)
        mask = makemask(smaskP, count)
    End If
    created = luaL_getsubtable(L, LUA_REGISTRYINDEX, DbCached(mHookKey, HOOKKEY))
    If created = 0 Then                           ' table just created?
        lua_pushstring L, DbCached(mKKey, "k")
        lua_setfield L, -2, DbCached(mModeKey, "__mode")
        lua_pushvalue L, -1
        lua_setmetatable L, -2                    ' metatable(hooktable) = itself
    End If
    checkstack L, L1, 1
    lua_pushthread L1
    lua_xmove L1, L, 1                            ' key (thread)
    lua_pushvalue L, arg + 1                      ' value (hook function)
    lua_rawset L, -3                              ' hooktable[L1] = hook
    lua_sethook L1, func, mask, count
    db_sethook = 0
End Function

' ldblib.c:395  static int db_gethook (lua_State *L)
Private Function db_gethook(ByVal L As Long) As Long
    Dim arg As Long
    Dim L1 As Long
    Dim mask As Long
    Dim hook As Long
    Dim extP As Long
    Dim maskStr As String
    Dim maskP As Long

    arg = 0
    L1 = getthread(L, VarPtr(arg))
    mask = lua_gethookmask(L1)
    hook = lua_gethook(L1)
    If hook = 0 Then                               ' no hook?
        lua_pushnil L
        db_gethook = 1
        Exit Function
    ElseIf hook <> FnPtr(AddressOf hookf) Then     ' external hook?
        extP = AllocCStringA("external hook")
        lua_pushstring L, extP
        MemFree extP
    Else                                           ' hook table must exist
        lua_getfield L, LUA_REGISTRYINDEX, DbCached(mHookKey, HOOKKEY)
        checkstack L, L1, 1
        lua_pushthread L1
        lua_xmove L1, L, 1
        lua_rawget L, -2                           ' 1st result = hooktable[L1]
        lua_remove L, -2                           ' remove hook table
    End If
    maskStr = unmakemask(mask)
    maskP = AllocCStringA(maskStr)
    lua_pushstring L, maskP                          ' 2nd result = mask
    MemFree maskP
    lua_pushinteger L, lua_gethookcount(L1)          ' 3rd result = count
    db_gethook = 3
End Function

' Write a VB string to stderr (lua_writestringerror).
Private Sub dbWriteErr(ByVal s As String)
    Dim p As Long
    p = AllocCStringA(s)
    crt_write_stderr p
    MemFree p
End Sub

' ldblib.c:420  static int db_debug (lua_State *L)
Private Function db_debug(ByVal L As Long) As Long
    Dim buf As Long
    Dim n As Long
    Dim status As Long
    Dim nameP As Long
    Dim errP As Long
    Dim stdinF As Long

    InitHookNames
    buf = MemAllocZero(250)
    stdinF = crt_stdstream(0)
    Do
        dbWriteErr "lua_debug> "
        If crt_getline(buf, 250, stdinF) = 0 Then
            MemFree buf
            db_debug = 0
            Exit Function
        End If
        If CStringA(buf) = "cont" & Chr$(10) Then
            MemFree buf
            db_debug = 0
            Exit Function
        End If
        nameP = AllocCStringA("=(debug command)")
        status = luaL_loadbufferx(L, buf, crt_strlen(buf), nameP, 0)
        MemFree nameP
        If status <> 0 Then
            errP = luaL_tolstring(L, -1, 0)
            dbWriteErr CStringA(errP) & Chr$(10)
        Else
            status = lua_pcallk(L, 0, 0, 0, 0, 0)
            If status <> 0 Then
                errP = luaL_tolstring(L, -1, 0)
                dbWriteErr CStringA(errP) & Chr$(10)
            End If
        End If
        lua_settop L, 0                            ' remove eventual returns
    Loop
End Function

' ldblib.c:435  static int db_traceback (lua_State *L)
Private Function db_traceback(ByVal L As Long) As Long
    Dim arg As Long
    Dim L1 As Long
    Dim msgP As Long
    Dim level As Long

    arg = 0
    L1 = getthread(L, VarPtr(arg))
    msgP = lua_tostring(L, arg + 1)
    If msgP = 0 And lua_isnoneornil(L, arg + 1) = 0 Then   ' non-string message?
        lua_pushvalue L, arg + 1                   ' return it untouched
    Else
        If L = L1 Then
            level = luaL_optinteger(L, arg + 2, 1)
        Else
            level = luaL_optinteger(L, arg + 2, 0)
        End If
        luaL_traceback L, L1, msgP, level
    End If
    db_traceback = 1
End Function

' ldblib.c:449  static int db_setcstacklimit (lua_State *L)
Private Function db_setcstacklimit(ByVal L As Long) As Long
    Dim limit As Long
    Dim res As Long
    limit = luaL_checkinteger(L, 1)
    res = lua_setcstacklimit(L, limit)
    lua_pushinteger L, res
    db_setcstacklimit = 1
End Function

' ldblib.c:479  LUAMOD_API int luaopen_debug (lua_State *L)
Public Function luaopen_debug(ByVal L As Long) As Long
    Dim regs(0 To 35) As Long
    Dim i As Long

    regs(0) = AllocCStringA("debug"):        regs(1) = FnPtr(AddressOf db_debug)
    regs(2) = AllocCStringA("getuservalue"): regs(3) = FnPtr(AddressOf db_getuservalue)
    regs(4) = AllocCStringA("gethook"):      regs(5) = FnPtr(AddressOf db_gethook)
    regs(6) = AllocCStringA("getinfo"):      regs(7) = FnPtr(AddressOf db_getinfo)
    regs(8) = AllocCStringA("getlocal"):     regs(9) = FnPtr(AddressOf db_getlocal)
    regs(10) = AllocCStringA("getregistry"): regs(11) = FnPtr(AddressOf db_getregistry)
    regs(12) = AllocCStringA("getmetatable"): regs(13) = FnPtr(AddressOf db_getmetatable)
    regs(14) = AllocCStringA("getupvalue"):  regs(15) = FnPtr(AddressOf db_getupvalue)
    regs(16) = AllocCStringA("upvaluejoin"): regs(17) = FnPtr(AddressOf db_upvaluejoin)
    regs(18) = AllocCStringA("upvalueid"):   regs(19) = FnPtr(AddressOf db_upvalueid)
    regs(20) = AllocCStringA("setuservalue"): regs(21) = FnPtr(AddressOf db_setuservalue)
    regs(22) = AllocCStringA("sethook"):     regs(23) = FnPtr(AddressOf db_sethook)
    regs(24) = AllocCStringA("setlocal"):    regs(25) = FnPtr(AddressOf db_setlocal)
    regs(26) = AllocCStringA("setmetatable"): regs(27) = FnPtr(AddressOf db_setmetatable)
    regs(28) = AllocCStringA("setupvalue"):  regs(29) = FnPtr(AddressOf db_setupvalue)
    regs(30) = AllocCStringA("traceback"):   regs(31) = FnPtr(AddressOf db_traceback)
    regs(32) = AllocCStringA("setcstacklimit"): regs(33) = FnPtr(AddressOf db_setcstacklimit)
    regs(34) = 0:                            regs(35) = 0

    lua_createtable L, 0, 17
    luaL_setfuncs L, VarPtr(regs(0)), 0
    For i = 0 To 33 Step 2
        If regs(i) <> 0 Then MemFree regs(i)
    Next i
    luaopen_debug = 1
End Function
