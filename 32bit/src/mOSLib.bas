Attribute VB_Name = "mOSLib"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\loslib.c (430 lines)
' Header : lualib.h
' Role   : Operating system library (time, date, clock, files, environment)
' Status : COMPLETE (verified by TestOSLib)
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'
' The Windows build of Lua uses the LUA_USE_WINDOWS strftime option list; the
' same list is accepted here. time_t is a 32-bit Long, matching lua_Integer.
'
' Function checklist (source line, C name):
'   [x]   142  os_execute     [x]   156  os_remove
'   [x]   163  os_rename      [x]   171  os_tmpname
'   [x]   182  os_getenv      [x]   188  os_clock
'   [x]   211  setfield       [x]   221  setboolfield
'   [x]   232  setallfields   [x]   245  getboolfield
'   [x]   253  getfield       [x]   274  checkoption
'   [x]   293  l_checktime    [x]   304  os_date
'   [x]   346  os_time        [x]   372  os_difftime
'   [x]   382  os_setlocale   [x]   394  os_exit
'   [x]   426  luaopen_os
'===============================================================================
Option Explicit

' Windows C runtime locale categories
Private Const LC_ALL As Long = 0
Private Const LC_COLLATE As Long = 1
Private Const LC_CTYPE As Long = 2
Private Const LC_MONETARY As Long = 3
Private Const LC_NUMERIC As Long = 4
Private Const LC_TIME As Long = 5

Private Const EXIT_SUCCESS As Long = 0
Private Const EXIT_FAILURE As Long = 1
Private Const CLOCKS_PER_SEC As Long = 1000
Private Const SIZETIMEFMT As Long = 250
Private Const TMPNAME_SIZE As Long = 260

' strftime options accepted by the Windows build of Lua 5.4.8
' (single-character group, then "||", then two-character group)
Private Const STRFTIMEOPTIONS As String = _
    "aAbBcdHIjmMpSUwWxXyYzZ%" & "||" & "#c#x#d#H#I#j#m#M#S#U#w#W#y#Y"

'--- execute / files ------------------------------------------------------------

' loslib.c:142  static int os_execute (lua_State *L)
Private Function os_execute(ByVal L As Long) As Long
    Dim cmd As Long
    Dim stat As Long
    cmd = luaL_optstring(L, 1, 0)
    stat = crt_system(cmd)
    If cmd <> 0 Then
        os_execute = luaL_execresult(L, stat)
    Else
        lua_pushboolean L, IIf(stat <> 0, 1, 0)
        os_execute = 1
    End If
End Function

' loslib.c:156  static int os_remove (lua_State *L)
Private Function os_remove(ByVal L As Long) As Long
    Dim filename As Long
    Dim ok As Long
    filename = luaL_checkstring(L, 1)
    ok = 0
    If crt_remove(filename) = 0 Then ok = 1
    os_remove = luaL_fileresult(L, ok, filename)
End Function

' loslib.c:163  static int os_rename (lua_State *L)
Private Function os_rename(ByVal L As Long) As Long
    Dim fromName As Long
    Dim toName As Long
    Dim ok As Long
    fromName = luaL_checkstring(L, 1)
    toName = luaL_checkstring(L, 2)
    ok = 0
    If crt_rename(fromName, toName) = 0 Then ok = 1
    os_rename = luaL_fileresult(L, ok, 0)
End Function

' loslib.c:171  static int os_tmpname (lua_State *L)
Private Function os_tmpname(ByVal L As Long) As Long
    Dim buff As Long
    Dim p As Long
    buff = MemAllocZero(TMPNAME_SIZE)
    p = crt_tmpnam(buff)
    If p = 0 Then
        MemFree buff
        os_tmpname = luaL_error(L, "unable to generate a unique filename")
        Exit Function
    End If
    lua_pushstring L, buff
    MemFree buff
    os_tmpname = 1
End Function

' loslib.c:182  static int os_getenv (lua_State *L)
Private Function os_getenv(ByVal L As Long) As Long
    Dim p As Long
    p = crt_getenv(luaL_checkstring(L, 1))
    If p = 0 Then
        lua_pushnil L
    Else
        lua_pushstring L, p
    End If
    os_getenv = 1
End Function

' loslib.c:188  static int os_clock (lua_State *L)
Private Function os_clock(ByVal L As Long) As Long
    lua_pushnumber L, CDbl(crt_clock()) / CDbl(CLOCKS_PER_SEC)
    os_clock = 1
End Function

'--- time / date ----------------------------------------------------------------

' loslib.c:211  static void setfield (lua_State *L, const char *key,
'                                        int value, int delta)
Private Sub setfield(ByVal L As Long, ByVal key As String, ByVal v As Long, _
                     ByVal delta As Long)
    Dim k As Long
    k = AllocCStringA(key)
    lua_pushinteger L, AddW32(v, delta)
    lua_setfield L, -2, k
    MemFree k
End Sub

' loslib.c:221  static void setboolfield (lua_State *L, const char *key, int value)
Private Sub setboolfield(ByVal L As Long, ByVal key As String, ByVal v As Long)
    Dim k As Long
    If v < 0 Then Exit Sub
    k = AllocCStringA(key)
    lua_pushboolean L, v
    lua_setfield L, -2, k
    MemFree k
End Sub

' loslib.c:232  static void setallfields (lua_State *L, struct tm *stm)
Private Sub setallfields(ByVal L As Long, ByVal stm As Long)
    setfield L, "year", MemGetLong(stm + TM_YEAR), 1900
    setfield L, "month", MemGetLong(stm + TM_MON), 1
    setfield L, "day", MemGetLong(stm + TM_MDAY), 0
    setfield L, "hour", MemGetLong(stm + TM_HOUR), 0
    setfield L, "min", MemGetLong(stm + TM_MIN), 0
    setfield L, "sec", MemGetLong(stm + TM_SEC), 0
    setfield L, "yday", MemGetLong(stm + TM_YDAY), 1
    setfield L, "wday", MemGetLong(stm + TM_WDAY), 1
    setboolfield L, "isdst", MemGetLong(stm + TM_ISDST)
End Sub

' loslib.c:245  static int getboolfield (lua_State *L, const char *key)
Private Function getboolfield(ByVal L As Long, ByVal key As String) As Long
    Dim k As Long
    Dim t As Long
    k = AllocCStringA(key)
    t = lua_getfield(L, -1, k)
    If t = LUA_TNIL Then
        getboolfield = -1
    Else
        getboolfield = lua_toboolean(L, -1)
    End If
    lua_pop L, 1
    MemFree k
End Function

' loslib.c:253  static int getfield (lua_State *L, const char *key, int d,
'                                     int delta)
Private Function getfield(ByVal L As Long, ByVal key As String, ByVal d As Long, _
                          ByVal delta As Long) As Long
    Dim k As Long
    Dim t As Long
    Dim isnum As Long
    Dim res As Long

    k = AllocCStringA(key)
    isnum = 0
    t = lua_getfield(L, -1, k)
    res = lua_tointegerx(L, -1, VarPtr(isnum))
    If isnum = 0 Then
        If t <> LUA_TNIL Then
            getfield = luaL_error1(L, "field '%s' is not an integer", k)
            Exit Function
        ElseIf d < 0 Then
            getfield = luaL_error1(L, "field '%s' missing in date table", k)
            Exit Function
        End If
        res = d
    Else
        If res >= 0 Then
            If res - delta > 2147483647 Then
                getfield = luaL_error1(L, "field '%s' is out-of-bound", k)
                Exit Function
            End If
        Else
            If res < AddW32(&H80000000, delta) Then
                getfield = luaL_error1(L, "field '%s' is out-of-bound", k)
                Exit Function
            End If
        End If
        res = SubW32(res, delta)
    End If
    lua_pop L, 1
    MemFree k
    getfield = res
End Function

' loslib.c:274  static const char *checkoption (lua_State *L, const char *conv,
'                                    ptrdiff_t convlen, char *buff)
Private Function checkoption(ByVal L As Long, ByVal conv As Long, _
                             ByVal convlen As Long, ByVal buff As Long) As Long
    Dim optList As Long
    Dim optionP As Long
    Dim oplen As Long
    Dim msg As Long

    optList = AllocCStringA(STRFTIMEOPTIONS)
    optionP = optList
    oplen = 1
    Do While MemGetByte(optionP) <> 0 And oplen <= convlen
        If MemGetByte(optionP) = Asc("|") Then
            oplen = oplen + 1
        ElseIf crt_memcmp(conv, optionP, oplen) = 0 Then
            crt_memcpy buff, conv, oplen
            MemPutByte buff + oplen, 0
            MemFree optList
            checkoption = conv + oplen
            Exit Function
        End If
        optionP = optionP + oplen
    Loop
    msg = luaO_pushfstring1(L, "invalid conversion specifier '%%%s'", conv)
    MemFree optList
    checkoption = luaL_argerror(L, 1, msg)
End Function

' loslib.c:293  static time_t l_checktime (lua_State *L, int arg)
Private Function l_checktime(ByVal L As Long, ByVal arg As Long) As Long
    l_checktime = luaL_checkinteger(L, arg)
End Function

' loslib.c:304  static int os_date (lua_State *L)
Private Function os_date(ByVal L As Long) As Long
    Dim slen As Long
    Dim s As Long
    Dim se As Long
    Dim t As Long
    Dim tp As Long
    Dim stm As Long
    Dim b As Long
    Dim buff As Long
    Dim reslen As Long
    Dim cc(0 To 3) As Byte

    slen = 0
    s = luaL_optlstring(L, 1, AllocCStringA("%c"), VarPtr(slen))
    If lua_isnoneornil(L, 2) <> 0 Then
        t = crt_time(0)
    Else
        t = l_checktime(L, 2)
    End If
    se = s + slen
    tp = t
    If MemGetByte(s) = Asc("!") Then
        stm = crt_gmtime(VarPtr(tp))
        s = s + 1
    Else
        stm = crt_localtime(VarPtr(tp))
    End If
    If stm = 0 Then
        os_date = luaL_error(L, "date result cannot be represented in this installation")
        Exit Function
    End If
    If MemGetByte(s) = Asc("*") And MemGetByte(s + 1) = Asc("t") And _
       MemGetByte(s + 2) = 0 Then
        lua_createtable L, 0, 9
        setallfields L, stm
    Else
        MemPutByte VarPtr(cc(0)), Asc("%")
        b = MemAllocZero(528)
        luaL_buffinit L, b
        Do While s < se
            If MemGetByte(s) <> Asc("%") Then
                luaL_addchar b, MemGetByte(s)
                s = s + 1
            Else
                buff = luaL_prepbuffsize(b, SIZETIMEFMT)
                s = s + 1
                s = checkoption(L, s, se - s, VarPtr(cc(1)))
                reslen = crt_strftime(buff, SIZETIMEFMT, VarPtr(cc(0)), stm)
                luaL_addsize b, reslen
            End If
        Loop
        luaL_pushresult b
        MemFree b
    End If
    os_date = 1
End Function

' loslib.c:346  static int os_time (lua_State *L)
Private Function os_time(ByVal L As Long) As Long
    Dim t As Long
    Dim ts As Long
    If lua_isnoneornil(L, 1) <> 0 Then
        t = crt_time(0)
    Else
        luaL_checktype L, 1, LUA_TTABLE
        lua_settop L, 1
        ts = MemAllocZero(TM_SIZE)
        MemPutLong ts + TM_YEAR, getfield(L, "year", -1, 1900)
        MemPutLong ts + TM_MON, getfield(L, "month", -1, 1)
        MemPutLong ts + TM_MDAY, getfield(L, "day", -1, 0)
        MemPutLong ts + TM_HOUR, getfield(L, "hour", 12, 0)
        MemPutLong ts + TM_MIN, getfield(L, "min", 0, 0)
        MemPutLong ts + TM_SEC, getfield(L, "sec", 0, 0)
        MemPutLong ts + TM_ISDST, getboolfield(L, "isdst")
        t = crt_mktime(ts)
        setallfields L, ts
        MemFree ts
    End If
    If t = -1 Then
        os_time = luaL_error(L, "time result cannot be represented in this installation")
        Exit Function
    End If
    lua_pushinteger L, t
    os_time = 1
End Function

' loslib.c:372  static int os_difftime (lua_State *L)
Private Function os_difftime(ByVal L As Long) As Long
    Dim t1 As Long
    Dim t2 As Long
    t1 = l_checktime(L, 1)
    t2 = l_checktime(L, 2)
    lua_pushnumber L, crt_difftime(t1, t2)
    os_difftime = 1
End Function

' loslib.c:382  static int os_setlocale (lua_State *L)
Private Function os_setlocale(ByVal L As Long) As Long
    Dim cat(0 To 5) As Long
    Dim names(0 To 6) As Long
    Dim i As Long
    Dim locName As Long
    Dim op As Long
    Dim p As Long

    cat(0) = LC_ALL:      cat(1) = LC_COLLATE: cat(2) = LC_CTYPE
    cat(3) = LC_MONETARY: cat(4) = LC_NUMERIC: cat(5) = LC_TIME

    names(0) = AllocCStringA("all")
    names(1) = AllocCStringA("collate")
    names(2) = AllocCStringA("ctype")
    names(3) = AllocCStringA("monetary")
    names(4) = AllocCStringA("numeric")
    names(5) = AllocCStringA("time")
    names(6) = 0

    locName = luaL_optstring(L, 1, 0)
    op = luaL_checkoption(L, 2, AllocCStringA("all"), VarPtr(names(0)))
    p = crt_setlocale(cat(op), locName)
    If p = 0 Then
        lua_pushnil L
    Else
        lua_pushstring L, p
    End If
    For i = 0 To 5
        MemFree names(i)
    Next i
    os_setlocale = 1
End Function

' loslib.c:394  static int os_exit (lua_State *L)
Private Function os_exit(ByVal L As Long) As Long
    Dim status As Long
    If lua_isboolean(L, 1) <> 0 Then
        If lua_toboolean(L, 1) <> 0 Then status = EXIT_SUCCESS Else status = EXIT_FAILURE
    Else
        status = luaL_optinteger(L, 1, EXIT_SUCCESS)
    End If
    If lua_toboolean(L, 2) <> 0 Then lua_close L
    crt_exit status
    os_exit = 0
End Function

'--- library registration -------------------------------------------------------

' loslib.c:426  LUAMOD_API int luaopen_os (lua_State *L)
Public Function luaopen_os(ByVal L As Long) As Long
    Dim regs(0 To 23) As Long
    Dim i As Long

    regs(0) = AllocCStringA("clock"):     regs(1) = FnPtr(AddressOf os_clock)
    regs(2) = AllocCStringA("date"):      regs(3) = FnPtr(AddressOf os_date)
    regs(4) = AllocCStringA("difftime"):  regs(5) = FnPtr(AddressOf os_difftime)
    regs(6) = AllocCStringA("execute"):   regs(7) = FnPtr(AddressOf os_execute)
    regs(8) = AllocCStringA("exit"):      regs(9) = FnPtr(AddressOf os_exit)
    regs(10) = AllocCStringA("getenv"):   regs(11) = FnPtr(AddressOf os_getenv)
    regs(12) = AllocCStringA("remove"):   regs(13) = FnPtr(AddressOf os_remove)
    regs(14) = AllocCStringA("rename"):   regs(15) = FnPtr(AddressOf os_rename)
    regs(16) = AllocCStringA("setlocale"): regs(17) = FnPtr(AddressOf os_setlocale)
    regs(18) = AllocCStringA("time"):     regs(19) = FnPtr(AddressOf os_time)
    regs(20) = AllocCStringA("tmpname"):  regs(21) = FnPtr(AddressOf os_tmpname)
    regs(22) = 0: regs(23) = 0

    lua_createtable L, 0, 11
    luaL_setfuncs L, VarPtr(regs(0)), 0
    For i = 0 To 21 Step 2
        MemFree regs(i)
    Next i
    luaopen_os = 1
End Function
