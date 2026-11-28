Attribute VB_Name = "modDeclare"
Option Explicit

'===============================================================================
' Lua 5.4.8 VB6 DLL - exported API declarations.
'
' The DLL is built from 32bit\Lua548VB6_32_AsDll.vbp and exports the names in
' 32bit\LUA.DEF. Copy the built 32bit\LUA.DLL next to LuaDemo.exe before
' running the demo.
'
' Arguments named L, idx, n, ... are Long because a lua_State*, stack index,
' lua_Integer and size_t are all 32-bit in this build. const char* arguments
' are ANSI C string pointers (Long); use the AnsiBytes helper in modDemo.
'
' Variadic C functions cannot be declared in VB6: lua_pushfstring,
' lua_pushvfstring, luaL_error and luaL_fileresult are intentionally absent.
'===============================================================================

'--- version and limits ---------------------------------------------------------
Public Const LUA_VERSION_NUM As Long = 504
Public Const LUA_MULTRET As Long = -1
Public Const LUA_REGISTRYINDEX As Long = -1001000
Public Const LUA_RIDX_MAINTHREAD As Long = 1
Public Const LUA_RIDX_GLOBALS As Long = 2
Public Const LUA_NOREF As Long = -2
Public Const LUA_REFNIL As Long = -1
Public Const LUA_MINSTACK As Long = 20
Public Const LUA_IDSIZE As Long = 60
Public Const LUA_LOADED_TABLE As String = "_LOADED"
Public Const LUA_PRELOAD_TABLE As String = "_PRELOAD"

'--- types ---------------------------------------------------------------------
Public Enum LuaType
    LUA_TNONE = -1
    LUA_TNIL = 0
    LUA_TBOOLEAN = 1
    LUA_TLIGHTUSERDATA = 2
    LUA_TNUMBER = 3
    LUA_TSTRING = 4
    LUA_TTABLE = 5
    LUA_TFUNCTION = 6
    LUA_TUSERDATA = 7
    LUA_TTHREAD = 8
End Enum

'--- thread status -------------------------------------------------------------
Public Enum LuaStatus
    LUA_OK = 0
    LUA_YIELD = 1
    LUA_ERRRUN = 2
    LUA_ERRSYNTAX = 3
    LUA_ERRMEM = 4
    LUA_ERRERR = 5
End Enum

'--- arithmetic and comparison operations --------------------------------------
Public Enum LuaArithOp
    LUA_OPADD = 0
    LUA_OPSUB = 1
    LUA_OPMUL = 2
    LUA_OPMOD = 3
    LUA_OPPOW = 4
    LUA_OPDIV = 5
    LUA_OPIDIV = 6
    LUA_OPBAND = 7
    LUA_OPBOR = 8
    LUA_OPBXOR = 9
    LUA_OPSHL = 10
    LUA_OPSHR = 11
    LUA_OPUNM = 12
    LUA_OPBNOT = 13
End Enum

Public Enum LuaCompareOp
    LUA_OPEQ = 0
    LUA_OPLT = 1
    LUA_OPLE = 2
End Enum

'--- garbage collector ---------------------------------------------------------
Public Enum LuaGCOption
    LUA_GCSTOP = 0
    LUA_GCRESTART = 1
    LUA_GCCOLLECT = 2
    LUA_GCCOUNT = 3
    LUA_GCCOUNTB = 4
    LUA_GCSTEP = 5
    LUA_GCSETPAUSE = 6
    LUA_GCSETSTEPMUL = 7
    LUA_GCISRUNNING = 9
    LUA_GCGEN = 10
    LUA_GCINC = 11
End Enum

'--- debug hooks ---------------------------------------------------------------
Public Enum LuaHookEvent
    LUA_HOOKCALL = 0
    LUA_HOOKRET = 1
    LUA_HOOKLINE = 2
    LUA_HOOKCOUNT = 3
    LUA_HOOKTAILCALL = 4
End Enum

Public Enum LuaHookMask
    LUA_MASKCALL = 1
    LUA_MASKRET = 2
    LUA_MASKLINE = 4
    LUA_MASKCOUNT = 8
End Enum

'===============================================================================
' State and stack
'===============================================================================
Public Declare Function lua_newstate Lib "LUA.DLL" Alias "lua_newstate" (ByVal alloc As Long, ByVal ud As Long) As Long
Public Declare Sub lua_close Lib "LUA.DLL" Alias "lua_close" (ByVal L As Long)
Public Declare Function lua_newthread Lib "LUA.DLL" Alias "lua_newthread" (ByVal L As Long) As Long
Public Declare Function lua_closethread Lib "LUA.DLL" Alias "lua_closethread" (ByVal L As Long, ByVal from_ As Long) As Long
Public Declare Function lua_resetthread Lib "LUA.DLL" Alias "lua_resetthread" (ByVal L As Long) As Long
Public Declare Function lua_atpanic Lib "LUA.DLL" Alias "lua_atpanic" (ByVal L As Long, ByVal panicf As Long) As Long
' Note: this port exports lua_version_api as a lua_Number by value, not a
' pointer as in the C API, so the declaration returns Double.
Public Declare Function lua_version Lib "LUA.DLL" Alias "lua_version" (ByVal L As Long) As Double
Public Declare Function lua_watermark Lib "LUA.DLL" Alias "lua_watermark" () As Long

Public Declare Function lua_gettop Lib "LUA.DLL" Alias "lua_gettop" (ByVal L As Long) As Long
Public Declare Sub lua_settop Lib "LUA.DLL" Alias "lua_settop" (ByVal L As Long, ByVal idx As Long)
Public Declare Function lua_absindex Lib "LUA.DLL" Alias "lua_absindex" (ByVal L As Long, ByVal idx As Long) As Long
Public Declare Function lua_checkstack Lib "LUA.DLL" Alias "lua_checkstack" (ByVal L As Long, ByVal n As Long) As Long
Public Declare Function lua_status Lib "LUA.DLL" Alias "lua_status" (ByVal L As Long) As Long
Public Declare Function lua_gc Lib "LUA.DLL" Alias "lua_gc" (ByVal L As Long, ByVal what As Long, ByVal a1 As Long, ByVal a2 As Long, ByVal a3 As Long) As Long
Public Declare Function lua_setcstacklimit Lib "LUA.DLL" Alias "lua_setcstacklimit" (ByVal L As Long, ByVal limit As Long) As Long
Public Declare Sub lua_copy Lib "LUA.DLL" Alias "lua_copy" (ByVal L As Long, ByVal from_ As Long, ByVal to_ As Long)
Public Declare Sub lua_rotate Lib "LUA.DLL" Alias "lua_rotate" (ByVal L As Long, ByVal idx As Long, ByVal n As Long)
Public Declare Sub lua_xmove Lib "LUA.DLL" Alias "lua_xmove" (ByVal from_ As Long, ByVal to_ As Long, ByVal n As Long)

'===============================================================================
' Push and read values
'===============================================================================
Public Declare Sub lua_pushnil Lib "LUA.DLL" Alias "lua_pushnil" (ByVal L As Long)
Public Declare Sub lua_pushboolean Lib "LUA.DLL" Alias "lua_pushboolean" (ByVal L As Long, ByVal b As Long)
Public Declare Sub lua_pushinteger Lib "LUA.DLL" Alias "lua_pushinteger" (ByVal L As Long, ByVal n As Long)
Public Declare Sub lua_pushnumber Lib "LUA.DLL" Alias "lua_pushnumber" (ByVal L As Long, ByVal n As Double)
Public Declare Sub lua_pushlstring Lib "LUA.DLL" Alias "lua_pushlstring" (ByVal L As Long, ByVal s As Long, ByVal len_ As Long)
Public Declare Sub lua_pushstring Lib "LUA.DLL" Alias "lua_pushstring" (ByVal L As Long, ByVal s As Long)
Public Declare Sub lua_pushlightuserdata Lib "LUA.DLL" Alias "lua_pushlightuserdata" (ByVal L As Long, ByVal p As Long)
Public Declare Function lua_pushthread Lib "LUA.DLL" Alias "lua_pushthread" (ByVal L As Long) As Long
Public Declare Sub lua_pushvalue Lib "LUA.DLL" Alias "lua_pushvalue" (ByVal L As Long, ByVal idx As Long)
Public Declare Sub lua_pushcclosure Lib "LUA.DLL" Alias "lua_pushcclosure" (ByVal L As Long, ByVal fn As Long, ByVal n As Long)
Public Declare Sub lua_pushvbclosure Lib "LUA.DLL" Alias "lua_pushvbclosure" (ByVal L As Long, ByVal fn As Long, ByVal n As Long)
Public Declare Function lua_stringtonumber Lib "LUA.DLL" Alias "lua_stringtonumber" (ByVal L As Long, ByVal s As Long) As Long

Public Declare Function lua_type Lib "LUA.DLL" Alias "lua_type" (ByVal L As Long, ByVal idx As Long) As Long
Public Declare Function lua_typename Lib "LUA.DLL" Alias "lua_typename" (ByVal L As Long, ByVal tp As Long) As Long
Public Declare Function lua_iscfunction Lib "LUA.DLL" Alias "lua_iscfunction" (ByVal L As Long, ByVal idx As Long) As Long
Public Declare Function lua_isinteger Lib "LUA.DLL" Alias "lua_isinteger" (ByVal L As Long, ByVal idx As Long) As Long
Public Declare Function lua_isnumber Lib "LUA.DLL" Alias "lua_isnumber" (ByVal L As Long, ByVal idx As Long) As Long
Public Declare Function lua_isstring Lib "LUA.DLL" Alias "lua_isstring" (ByVal L As Long, ByVal idx As Long) As Long
Public Declare Function lua_isuserdata Lib "LUA.DLL" Alias "lua_isuserdata" (ByVal L As Long, ByVal idx As Long) As Long
Public Declare Function lua_isyieldable Lib "LUA.DLL" Alias "lua_isyieldable" (ByVal L As Long) As Long
Public Declare Function lua_toboolean Lib "LUA.DLL" Alias "lua_toboolean" (ByVal L As Long, ByVal idx As Long) As Long
Public Declare Function lua_tointegerx Lib "LUA.DLL" Alias "lua_tointegerx" (ByVal L As Long, ByVal idx As Long, ByRef isnum As Long) As Long
Public Declare Function lua_tonumberx Lib "LUA.DLL" Alias "lua_tonumberx" (ByVal L As Long, ByVal idx As Long, ByRef isnum As Long) As Double
Public Declare Function lua_tolstring Lib "LUA.DLL" Alias "lua_tolstring" (ByVal L As Long, ByVal idx As Long, ByRef len_ As Long) As Long
Public Declare Function lua_tocfunction Lib "LUA.DLL" Alias "lua_tocfunction" (ByVal L As Long, ByVal idx As Long) As Long
Public Declare Function lua_topointer Lib "LUA.DLL" Alias "lua_topointer" (ByVal L As Long, ByVal idx As Long) As Long
Public Declare Function lua_tothread Lib "LUA.DLL" Alias "lua_tothread" (ByVal L As Long, ByVal idx As Long) As Long
Public Declare Function lua_touserdata Lib "LUA.DLL" Alias "lua_touserdata" (ByVal L As Long, ByVal idx As Long) As Long

'===============================================================================
' Tables
'===============================================================================
Public Declare Sub lua_createtable Lib "LUA.DLL" Alias "lua_createtable" (ByVal L As Long, ByVal narr As Long, ByVal nrec As Long)
Public Declare Function lua_gettable Lib "LUA.DLL" Alias "lua_gettable" (ByVal L As Long, ByVal idx As Long) As Long
Public Declare Function lua_getfield Lib "LUA.DLL" Alias "lua_getfield" (ByVal L As Long, ByVal idx As Long, ByVal k As Long) As Long
Public Declare Function lua_geti Lib "LUA.DLL" Alias "lua_geti" (ByVal L As Long, ByVal idx As Long, ByVal n As Long) As Long
Public Declare Function lua_getglobal Lib "LUA.DLL" Alias "lua_getglobal" (ByVal L As Long, ByVal nm As Long) As Long
Public Declare Function lua_rawget Lib "LUA.DLL" Alias "lua_rawget" (ByVal L As Long, ByVal idx As Long) As Long
Public Declare Function lua_rawgeti Lib "LUA.DLL" Alias "lua_rawgeti" (ByVal L As Long, ByVal idx As Long, ByVal n As Long) As Long
Public Declare Function lua_rawgetp Lib "LUA.DLL" Alias "lua_rawgetp" (ByVal L As Long, ByVal idx As Long, ByVal p As Long) As Long

Public Declare Sub lua_settable Lib "LUA.DLL" Alias "lua_settable" (ByVal L As Long, ByVal idx As Long)
Public Declare Sub lua_setfield Lib "LUA.DLL" Alias "lua_setfield" (ByVal L As Long, ByVal idx As Long, ByVal k As Long)
Public Declare Sub lua_seti Lib "LUA.DLL" Alias "lua_seti" (ByVal L As Long, ByVal idx As Long, ByVal n As Long)
Public Declare Sub lua_setglobal Lib "LUA.DLL" Alias "lua_setglobal" (ByVal L As Long, ByVal nm As Long)
Public Declare Sub lua_rawset Lib "LUA.DLL" Alias "lua_rawset" (ByVal L As Long, ByVal idx As Long)
Public Declare Sub lua_rawseti Lib "LUA.DLL" Alias "lua_rawseti" (ByVal L As Long, ByVal idx As Long, ByVal n As Long)
Public Declare Sub lua_rawsetp Lib "LUA.DLL" Alias "lua_rawsetp" (ByVal L As Long, ByVal idx As Long, ByVal p As Long)

Public Declare Function lua_getmetatable Lib "LUA.DLL" Alias "lua_getmetatable" (ByVal L As Long, ByVal obj As Long) As Long
Public Declare Function lua_setmetatable Lib "LUA.DLL" Alias "lua_setmetatable" (ByVal L As Long, ByVal obj As Long) As Long
Public Declare Function lua_next Lib "LUA.DLL" Alias "lua_next" (ByVal L As Long, ByVal idx As Long) As Long
Public Declare Function lua_rawlen Lib "LUA.DLL" Alias "lua_rawlen" (ByVal L As Long, ByVal idx As Long) As Long
Public Declare Function lua_rawequal Lib "LUA.DLL" Alias "lua_rawequal" (ByVal L As Long, ByVal idx1 As Long, ByVal idx2 As Long) As Long
Public Declare Function lua_compare Lib "LUA.DLL" Alias "lua_compare" (ByVal L As Long, ByVal idx1 As Long, ByVal idx2 As Long, ByVal op As Long) As Long
Public Declare Sub lua_arith Lib "LUA.DLL" Alias "lua_arith" (ByVal L As Long, ByVal op As Long)
Public Declare Sub lua_len Lib "LUA.DLL" Alias "lua_len" (ByVal L As Long, ByVal idx As Long)
Public Declare Sub lua_concat Lib "LUA.DLL" Alias "lua_concat" (ByVal L As Long, ByVal n As Long)

'===============================================================================
' Calls and coroutines
'===============================================================================
Public Declare Sub lua_callk Lib "LUA.DLL" Alias "lua_callk" (ByVal L As Long, ByVal nargs As Long, ByVal nresults As Long, ByVal ctx As Long, ByVal k As Long)
Public Declare Function lua_pcallk Lib "LUA.DLL" Alias "lua_pcallk" (ByVal L As Long, ByVal nargs As Long, ByVal nresults As Long, ByVal errfunc As Long, ByVal ctx As Long, ByVal k As Long) As Long
Public Declare Function lua_yieldk Lib "LUA.DLL" Alias "lua_yieldk" (ByVal L As Long, ByVal nresults As Long, ByVal ctx As Long, ByVal k As Long) As Long
Public Declare Function lua_resume Lib "LUA.DLL" Alias "lua_resume" (ByVal L As Long, ByVal from_ As Long, ByVal nargs As Long, ByRef nresults As Long) As Long
Public Declare Function lua_load Lib "LUA.DLL" Alias "lua_load" (ByVal L As Long, ByVal reader As Long, ByVal data As Long, ByVal chunkname As Long, ByVal mode As Long) As Long
Public Declare Function lua_dump Lib "LUA.DLL" Alias "lua_dump" (ByVal L As Long, ByVal writer As Long, ByVal data As Long, ByVal strip As Long) As Long
Public Declare Function lua_error Lib "LUA.DLL" Alias "lua_error" (ByVal L As Long) As Long

'===============================================================================
' Debug API
'===============================================================================
Public Declare Function lua_getstack Lib "LUA.DLL" Alias "lua_getstack" (ByVal L As Long, ByVal level As Long, ByVal ar As Long) As Long
Public Declare Function lua_getinfo Lib "LUA.DLL" Alias "lua_getinfo" (ByVal L As Long, ByVal what As Long, ByVal ar As Long) As Long
Public Declare Function lua_getlocal Lib "LUA.DLL" Alias "lua_getlocal" (ByVal L As Long, ByVal ar As Long, ByVal n As Long) As Long
Public Declare Function lua_setlocal Lib "LUA.DLL" Alias "lua_setlocal" (ByVal L As Long, ByVal ar As Long, ByVal n As Long) As Long
Public Declare Function lua_getupvalue Lib "LUA.DLL" Alias "lua_getupvalue" (ByVal L As Long, ByVal funcindex As Long, ByVal n As Long) As Long
Public Declare Function lua_setupvalue Lib "LUA.DLL" Alias "lua_setupvalue" (ByVal L As Long, ByVal funcindex As Long, ByVal n As Long) As Long
Public Declare Function lua_upvalueid Lib "LUA.DLL" Alias "lua_upvalueid" (ByVal L As Long, ByVal fidx As Long, ByVal n As Long) As Long
Public Declare Sub lua_upvaluejoin Lib "LUA.DLL" Alias "lua_upvaluejoin" (ByVal L As Long, ByVal fidx1 As Long, ByVal n1 As Long, ByVal fidx2 As Long, ByVal n2 As Long)
Public Declare Sub lua_sethook Lib "LUA.DLL" Alias "lua_sethook" (ByVal L As Long, ByVal fn As Long, ByVal mask As Long, ByVal count As Long)
Public Declare Function lua_gethook Lib "LUA.DLL" Alias "lua_gethook" (ByVal L As Long) As Long
Public Declare Function lua_gethookmask Lib "LUA.DLL" Alias "lua_gethookmask" (ByVal L As Long) As Long
Public Declare Function lua_gethookcount Lib "LUA.DLL" Alias "lua_gethookcount" (ByVal L As Long) As Long

'===============================================================================
' Allocation, userdata, warnings
'===============================================================================
Public Declare Function lua_getallocf Lib "LUA.DLL" Alias "lua_getallocf" (ByVal L As Long, ByRef ud As Long) As Long
Public Declare Sub lua_setallocf Lib "LUA.DLL" Alias "lua_setallocf" (ByVal L As Long, ByVal f As Long, ByVal ud As Long)
Public Declare Function lua_newuserdatauv Lib "LUA.DLL" Alias "lua_newuserdatauv" (ByVal L As Long, ByVal sz As Long, ByVal nuvalue As Long) As Long
Public Declare Function lua_getiuservalue Lib "LUA.DLL" Alias "lua_getiuservalue" (ByVal L As Long, ByVal idx As Long, ByVal n As Long) As Long
Public Declare Function lua_setiuservalue Lib "LUA.DLL" Alias "lua_setiuservalue" (ByVal L As Long, ByVal idx As Long, ByVal n As Long) As Long
Public Declare Sub lua_setwarnf Lib "LUA.DLL" Alias "lua_setwarnf" (ByVal L As Long, ByVal f As Long, ByVal ud As Long)
Public Declare Sub lua_warning Lib "LUA.DLL" Alias "lua_warning" (ByVal L As Long, ByVal msg As Long, ByVal tocont As Long)
Public Declare Sub lua_toclose Lib "LUA.DLL" Alias "lua_toclose" (ByVal L As Long, ByVal idx As Long)
Public Declare Sub lua_closeslot Lib "LUA.DLL" Alias "lua_closeslot" (ByVal L As Long, ByVal idx As Long)

'===============================================================================
' Auxiliary library
'===============================================================================
Public Declare Function luaL_newstate Lib "LUA.DLL" Alias "luaL_newstate" () As Long
Public Declare Sub luaL_openlibs Lib "LUA.DLL" Alias "luaL_openlibs" (ByVal L As Long)
Public Declare Function luaL_loadstring Lib "LUA.DLL" Alias "luaL_loadstring" (ByVal L As Long, ByVal s As Long) As Long
Public Declare Function luaL_loadbufferx Lib "LUA.DLL" Alias "luaL_loadbufferx" (ByVal L As Long, ByVal buff As Long, ByVal sz As Long, ByVal nm As Long, ByVal mode As Long) As Long
Public Declare Function luaL_loadfilex Lib "LUA.DLL" Alias "luaL_loadfilex" (ByVal L As Long, ByVal filename As Long, ByVal mode As Long) As Long

Public Declare Sub luaL_checkany Lib "LUA.DLL" Alias "luaL_checkany" (ByVal L As Long, ByVal arg As Long)
Public Declare Function luaL_checkinteger Lib "LUA.DLL" Alias "luaL_checkinteger" (ByVal L As Long, ByVal arg As Long) As Long
Public Declare Function luaL_optinteger Lib "LUA.DLL" Alias "luaL_optinteger" (ByVal L As Long, ByVal arg As Long, ByVal dflt As Long) As Long
Public Declare Function luaL_checknumber Lib "LUA.DLL" Alias "luaL_checknumber" (ByVal L As Long, ByVal arg As Long) As Double
Public Declare Function luaL_optnumber Lib "LUA.DLL" Alias "luaL_optnumber" (ByVal L As Long, ByVal arg As Long, ByVal dflt As Double) As Double
Public Declare Function luaL_checklstring Lib "LUA.DLL" Alias "luaL_checklstring" (ByVal L As Long, ByVal arg As Long, ByRef len_ As Long) As Long
Public Declare Function luaL_optlstring Lib "LUA.DLL" Alias "luaL_optlstring" (ByVal L As Long, ByVal arg As Long, ByVal dflt As Long, ByRef len_ As Long) As Long
Public Declare Sub luaL_checktype Lib "LUA.DLL" Alias "luaL_checktype" (ByVal L As Long, ByVal arg As Long, ByVal t As Long)
Public Declare Sub luaL_checkstack Lib "LUA.DLL" Alias "luaL_checkstack" (ByVal L As Long, ByVal sz As Long, ByVal msg As Long)
Public Declare Function luaL_checkoption Lib "LUA.DLL" Alias "luaL_checkoption" (ByVal L As Long, ByVal arg As Long, ByVal dflt As Long, ByVal lst As Long) As Long
Public Declare Sub luaL_checkversion_ Lib "LUA.DLL" Alias "luaL_checkversion_" (ByVal L As Long, ByVal ver As Double, ByVal sz As Long)
Public Declare Function luaL_argerror Lib "LUA.DLL" Alias "luaL_argerror" (ByVal L As Long, ByVal arg As Long, ByVal extramsg As Long) As Long
Public Declare Function luaL_typeerror Lib "LUA.DLL" Alias "luaL_typeerror" (ByVal L As Long, ByVal arg As Long, ByVal tname As Long) As Long

Public Declare Function luaL_getmetafield Lib "LUA.DLL" Alias "luaL_getmetafield" (ByVal L As Long, ByVal obj As Long, ByVal e As Long) As Long
Public Declare Function luaL_callmeta Lib "LUA.DLL" Alias "luaL_callmeta" (ByVal L As Long, ByVal obj As Long, ByVal e As Long) As Long
Public Declare Function luaL_getsubtable Lib "LUA.DLL" Alias "luaL_getsubtable" (ByVal L As Long, ByVal idx As Long, ByVal fname As Long) As Long
Public Declare Function luaL_newmetatable Lib "LUA.DLL" Alias "luaL_newmetatable" (ByVal L As Long, ByVal tname As Long) As Long
Public Declare Sub luaL_setmetatable Lib "LUA.DLL" Alias "luaL_setmetatable" (ByVal L As Long, ByVal tname As Long)
Public Declare Function luaL_testudata Lib "LUA.DLL" Alias "luaL_testudata" (ByVal L As Long, ByVal ud As Long, ByVal tname As Long) As Long
Public Declare Function luaL_checkudata Lib "LUA.DLL" Alias "luaL_checkudata" (ByVal L As Long, ByVal ud As Long, ByVal tname As Long) As Long
Public Declare Sub luaL_setfuncs Lib "LUA.DLL" Alias "luaL_setfuncs" (ByVal L As Long, ByVal l As Long, ByVal nup As Long)
Public Declare Sub luaL_requiref Lib "LUA.DLL" Alias "luaL_requiref" (ByVal L As Long, ByVal modname As Long, ByVal openf As Long, ByVal glb As Long)
Public Declare Function luaL_ref Lib "LUA.DLL" Alias "luaL_ref" (ByVal L As Long, ByVal t As Long) As Long
Public Declare Sub luaL_unref Lib "LUA.DLL" Alias "luaL_unref" (ByVal L As Long, ByVal t As Long, ByVal ref As Long)
Public Declare Function luaL_len Lib "LUA.DLL" Alias "luaL_len" (ByVal L As Long, ByVal idx As Long) As Long
Public Declare Function luaL_tolstring Lib "LUA.DLL" Alias "luaL_tolstring" (ByVal L As Long, ByVal idx As Long, ByRef len_ As Long) As Long
Public Declare Function luaL_gsub Lib "LUA.DLL" Alias "luaL_gsub" (ByVal L As Long, ByVal s As Long, ByVal p As Long, ByVal r As Long) As Long
Public Declare Sub luaL_traceback Lib "LUA.DLL" Alias "luaL_traceback" (ByVal L As Long, ByVal L1 As Long, ByVal msg As Long, ByVal level As Long)
Public Declare Sub luaL_where Lib "LUA.DLL" Alias "luaL_where" (ByVal L As Long, ByVal level As Long)

Public Declare Sub luaL_buffinit Lib "LUA.DLL" Alias "luaL_buffinit" (ByVal L As Long, ByVal B As Long)
Public Declare Function luaL_buffinitsize Lib "LUA.DLL" Alias "luaL_buffinitsize" (ByVal L As Long, ByVal B As Long, ByVal sz As Long) As Long
Public Declare Function luaL_prepbuffsize Lib "LUA.DLL" Alias "luaL_prepbuffsize" (ByVal B As Long, ByVal sz As Long) As Long
Public Declare Sub luaL_pushresult Lib "LUA.DLL" Alias "luaL_pushresult" (ByVal B As Long)
Public Declare Sub luaL_pushresultsize Lib "LUA.DLL" Alias "luaL_pushresultsize" (ByVal B As Long, ByVal sz As Long)
Public Declare Sub luaL_addvalue Lib "LUA.DLL" Alias "luaL_addvalue" (ByVal B As Long)
Public Declare Sub luaL_addlstring Lib "LUA.DLL" Alias "luaL_addlstring" (ByVal B As Long, ByVal s As Long, ByVal l As Long)
Public Declare Sub luaL_addstring Lib "LUA.DLL" Alias "luaL_addstring" (ByVal B As Long, ByVal s As Long)
Public Declare Sub luaL_addgsub Lib "LUA.DLL" Alias "luaL_addgsub" (ByVal B As Long, ByVal s As Long, ByVal p As Long, ByVal r As Long)
Public Declare Function luaL_execresult Lib "LUA.DLL" Alias "luaL_execresult" (ByVal L As Long, ByVal stat As Long) As Long

'===============================================================================
' Library openers
'===============================================================================
Public Declare Function luaopen_base Lib "LUA.DLL" Alias "luaopen_base" (ByVal L As Long) As Long
Public Declare Function luaopen_coroutine Lib "LUA.DLL" Alias "luaopen_coroutine" (ByVal L As Long) As Long
Public Declare Function luaopen_debug Lib "LUA.DLL" Alias "luaopen_debug" (ByVal L As Long) As Long
Public Declare Function luaopen_io Lib "LUA.DLL" Alias "luaopen_io" (ByVal L As Long) As Long
Public Declare Function luaopen_math Lib "LUA.DLL" Alias "luaopen_math" (ByVal L As Long) As Long
Public Declare Function luaopen_os Lib "LUA.DLL" Alias "luaopen_os" (ByVal L As Long) As Long
Public Declare Function luaopen_package Lib "LUA.DLL" Alias "luaopen_package" (ByVal L As Long) As Long
Public Declare Function luaopen_string Lib "LUA.DLL" Alias "luaopen_string" (ByVal L As Long) As Long
Public Declare Function luaopen_table Lib "LUA.DLL" Alias "luaopen_table" (ByVal L As Long) As Long
Public Declare Function luaopen_utf8 Lib "LUA.DLL" Alias "luaopen_utf8" (ByVal L As Long) As Long

'===============================================================================
' Not declared: variadic C functions
'
'   lua_pushfstring(lua_State *, const char *, ...)
'   lua_pushvfstring(lua_State *, const char *, va_list)
'   luaL_error(lua_State *, const char *, ...)
'   luaL_fileresult(lua_State *, int, const char *, ...)
'
' VB6 cannot build a C varargs call. Use lua_pushstring/lua_pushlstring or
' luaL_tolstring from VB code; luaL_fileresult is usually replaced by
' luaL_execresult or a direct push of the Win32 error text.
'===============================================================================
