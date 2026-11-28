Attribute VB_Name = "mCoroLib"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\lcorolib.c (210 lines)
' Header : lualib.h
' Role   : Coroutine library (create, resume, yield, status, wrap, close)
' Status : COMPLETE (verified by TestCoroLib)
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'
' Function checklist (source line, C name):
'   [x]   21  getco
'   [x]   32  auxresume
'   [x]   56  luaB_coresume
'   [x]   73  luaB_auxwrap
'   [x]   95  luaB_cocreate
'   [x]  105  luaB_cowrap
'   [x]  112  luaB_yield
'   [x]  127  auxstatus
'   [x]  149  luaB_costatus
'   [x]  156  luaB_yieldable
'   [x]  163  luaB_corunning
'   [x]  170  luaB_close
'   [x]  206  luaopen_coroutine
'===============================================================================
Option Explicit

Private Const COS_RUN As Long = 0
Private Const COS_DEAD As Long = 1
Private Const COS_YIELD As Long = 2
Private Const COS_NORM As Long = 3

Private Function statname(ByVal idx As Long) As String
    Select Case idx
        Case COS_RUN: statname = "running"
        Case COS_DEAD: statname = "dead"
        Case COS_YIELD: statname = "suspended"
        Case Else: statname = "normal"
    End Select
End Function

' lcorolib.c:21  static lua_State *getco (lua_State *L)
Private Function getco(ByVal L As Long) As Long
    Dim co As Long
    Dim tp As Long
    co = lua_tothread(L, 1)
    tp = AllocCStringA("thread")
    luaL_argexpected L, (co <> 0), 1, tp
    MemFree tp
    getco = co
End Function

' lcorolib.c:32  static int auxresume (lua_State *L, lua_State *co, int narg)
Private Function auxresume(ByVal L As Long, ByVal co As Long, ByVal narg As Long) As Long
    Dim status As Long
    Dim nres As Long
    Dim p As Long

    If lua_checkstack(co, narg) = 0 Then
        p = AllocCStringA("too many arguments to resume")
        lua_pushstring L, p
        MemFree p
        auxresume = -1                             ' error flag
        Exit Function
    End If
    lua_xmove L, co, narg
    nres = 0
    status = lua_resume(co, L, narg, VarPtr(nres))
    If status = LUA_OK Or status = LUA_YIELD Then
        If lua_checkstack(L, nres + 1) = 0 Then
            lua_pop co, nres                       ' remove results anyway
            p = AllocCStringA("too many results to resume")
            lua_pushstring L, p
            MemFree p
            auxresume = -1
            Exit Function
        End If
        lua_xmove co, L, nres                      ' move yielded values
        auxresume = nres
    Else
        lua_xmove co, L, 1                         ' move error message
        auxresume = -1
    End If
End Function

' lcorolib.c:56  static int luaB_coresume (lua_State *L)
Private Function luaB_coresume(ByVal L As Long) As Long
    Dim co As Long
    Dim r As Long
    co = getco(L)
    r = auxresume(L, co, lua_gettop(L) - 1)
    If r < 0 Then
        lua_pushboolean L, 0
        lua_insert L, -2
        luaB_coresume = 2                          ' false + error message
    Else
        lua_pushboolean L, 1
        lua_insert L, -(r + 1)
        luaB_coresume = r + 1                      ' true + results
    End If
End Function

' lcorolib.c:73  static int luaB_auxwrap (lua_State *L)
Private Function luaB_auxwrap(ByVal L As Long) As Long
    Dim co As Long
    Dim r As Long
    Dim stat As Long

    co = lua_tothread(L, lua_upvalueindex(1))
    r = auxresume(L, co, lua_gettop(L))
    If r < 0 Then                                  ' error?
        stat = lua_status(co)
        If stat <> LUA_OK And stat <> LUA_YIELD Then  ' error in coroutine?
            stat = lua_closethread(co, L)          ' close its tbc variables
            lua_xmove co, L, 1                     ' move error message
        End If
        If stat <> LUA_ERRMEM Then
            If lua_type(L, -1) = LUA_TSTRING Then
                luaL_where L, 1                    ' add extra info
                lua_insert L, -2
                lua_concat L, 2
            End If
        End If
        luaB_auxwrap = lua_error(L)                ' propagate error
    Else
        luaB_auxwrap = r
    End If
End Function

' lcorolib.c:95  static int luaB_cocreate (lua_State *L)
Private Function luaB_cocreate(ByVal L As Long) As Long
    Dim NL As Long
    luaL_checktype L, 1, LUA_TFUNCTION
    NL = lua_newthread(L)
    lua_pushvalue L, 1                             ' move function to top
    lua_xmove L, NL, 1                             ' move function from L to NL
    luaB_cocreate = 1
End Function

' lcorolib.c:105  static int luaB_cowrap (lua_State *L)
Private Function luaB_cowrap(ByVal L As Long) As Long
    luaB_cocreate L
    lua_pushcclosure L, FnPtr(AddressOf luaB_auxwrap), 1
    luaB_cowrap = 1
End Function

' lcorolib.c:112  static int luaB_yield (lua_State *L)
Private Function luaB_yield(ByVal L As Long) As Long
    luaB_yield = lua_yieldk(L, lua_gettop(L), 0, 0)
End Function

' lcorolib.c:127  static int auxstatus (lua_State *L, lua_State *co)
Private Function auxstatus(ByVal L As Long, ByVal co As Long) As Long
    Dim ar As Long

    If L = co Then
        auxstatus = COS_RUN
        Exit Function
    End If
    Select Case lua_status(co)
        Case LUA_YIELD
            auxstatus = COS_YIELD
        Case LUA_OK
            ar = MemAllocZero(DB_SIZE)
            If lua_getstack(co, 0, ar) <> 0 Then   ' does it have frames?
                auxstatus = COS_NORM               ' it is running
            ElseIf lua_gettop(co) = 0 Then
                auxstatus = COS_DEAD
            Else
                auxstatus = COS_YIELD              ' initial state
            End If
            MemFree ar
        Case Else                                  ' some error
            auxstatus = COS_DEAD
    End Select
End Function

' lcorolib.c:149  static int luaB_costatus (lua_State *L)
Private Function luaB_costatus(ByVal L As Long) As Long
    Dim co As Long
    Dim p As Long
    co = getco(L)
    p = AllocCStringA(statname(auxstatus(L, co)))
    lua_pushstring L, p
    MemFree p
    luaB_costatus = 1
End Function

' lcorolib.c:156  static int luaB_yieldable (lua_State *L)
Private Function luaB_yieldable(ByVal L As Long) As Long
    Dim co As Long
    If lua_isnone(L, 1) <> 0 Then
        co = L
    Else
        co = getco(L)
    End If
    If lua_isyieldable(co) <> 0 Then
        lua_pushboolean L, 1
    Else
        lua_pushboolean L, 0
    End If
    luaB_yieldable = 1
End Function

' lcorolib.c:163  static int luaB_corunning (lua_State *L)
Private Function luaB_corunning(ByVal L As Long) As Long
    Dim ismain As Long
    ismain = lua_pushthread(L)
    lua_pushboolean L, ismain
    luaB_corunning = 2
End Function

' lcorolib.c:170  static int luaB_close (lua_State *L)
Private Function luaB_close(ByVal L As Long) As Long
    Dim co As Long
    Dim status As Long

    co = getco(L)
    status = auxstatus(L, co)
    Select Case status
        Case COS_DEAD, COS_YIELD
            status = lua_closethread(co, L)
            If status = LUA_OK Then
                lua_pushboolean L, 1
                luaB_close = 1
            Else
                lua_pushboolean L, 0
                lua_xmove co, L, 1                 ' move error message
                luaB_close = 2
            End If
        Case Else                                  ' normal or running
            luaB_close = luaL_error(L, "cannot close a " & statname(status) & " coroutine")
    End Select
End Function

' lcorolib.c:206  LUAMOD_API int luaopen_coroutine (lua_State *L)
Public Function luaopen_coroutine(ByVal L As Long) As Long
    Dim regs(0 To 17) As Long
    Dim i As Long

    regs(0) = AllocCStringA("create"):      regs(1) = FnPtr(AddressOf luaB_cocreate)
    regs(2) = AllocCStringA("resume"):      regs(3) = FnPtr(AddressOf luaB_coresume)
    regs(4) = AllocCStringA("running"):     regs(5) = FnPtr(AddressOf luaB_corunning)
    regs(6) = AllocCStringA("status"):      regs(7) = FnPtr(AddressOf luaB_costatus)
    regs(8) = AllocCStringA("wrap"):        regs(9) = FnPtr(AddressOf luaB_cowrap)
    regs(10) = AllocCStringA("yield"):      regs(11) = FnPtr(AddressOf luaB_yield)
    regs(12) = AllocCStringA("isyieldable"): regs(13) = FnPtr(AddressOf luaB_yieldable)
    regs(14) = AllocCStringA("close"):      regs(15) = FnPtr(AddressOf luaB_close)
    regs(16) = 0: regs(17) = 0

    lua_createtable L, 0, 8
    luaL_setfuncs L, VarPtr(regs(0)), 0
    For i = 0 To 15 Step 2
        If regs(i) <> 0 Then MemFree regs(i)
    Next i
    luaopen_coroutine = 1
End Function
