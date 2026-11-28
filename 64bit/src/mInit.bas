Attribute VB_Name = "mInit"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\linit.c (52 lines)
' Header : lualib.h
' Role   : luaL_openlibs: library registration
' Status : COMPLETE (verified by TestInit)
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'
' Function checklist (source line, C name):
'   [x]    57  luaL_openlibs
'===============================================================================
Option Explicit

' linit.c:57  LUALIB_API void luaL_openlibs (lua_State *L)
Public Sub luaL_openlibs(ByVal L As Long)
    Dim libs(0 To 21) As Long
    Dim i As Long

    ' loadedlibs[]: name, open function (NULL-terminated)
    libs(0) = AllocCStringA(LUA_GNAME):        libs(1) = FnPtr(AddressOf luaopen_base)
    libs(2) = AllocCStringA(LUA_LOADLIBNAME):  libs(3) = FnPtr(AddressOf luaopen_package)
    libs(4) = AllocCStringA(LUA_COLIBNAME):    libs(5) = FnPtr(AddressOf luaopen_coroutine)
    libs(6) = AllocCStringA(LUA_TABLIBNAME):   libs(7) = FnPtr(AddressOf luaopen_table)
    libs(8) = AllocCStringA(LUA_IOLIBNAME):    libs(9) = FnPtr(AddressOf luaopen_io)
    libs(10) = AllocCStringA(LUA_OSLIBNAME):   libs(11) = FnPtr(AddressOf luaopen_os)
    libs(12) = AllocCStringA(LUA_STRLIBNAME):  libs(13) = FnPtr(AddressOf luaopen_string)
    libs(14) = AllocCStringA(LUA_MATHLIBNAME): libs(15) = FnPtr(AddressOf luaopen_math)
    libs(16) = AllocCStringA(LUA_UTF8LIBNAME): libs(17) = FnPtr(AddressOf luaopen_utf8)
    libs(18) = AllocCStringA(LUA_DBLIBNAME):   libs(19) = FnPtr(AddressOf luaopen_debug)
    libs(20) = 0: libs(21) = 0

    i = 0
    Do While libs(i) <> 0
        luaL_requiref L, libs(i), libs(i + 1), 1
        lua_pop L, 1                               ' remove lib
        MemFree libs(i)
        i = i + 2
    Loop
End Sub
