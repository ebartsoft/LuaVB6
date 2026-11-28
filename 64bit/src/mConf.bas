Attribute VB_Name = "mConf"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Configuration constants derived from lua.h, luaconf.h and llimits.h.
'
' Build profile (see docs/ANALYSIS.md, decision D1):
'   lua_Number  = Double
'   lua_Integer = Long   (32-bit; equivalent to Lua's LUA_INT_TYPE == LUA_INT_INT)
'   size_t      = Long   (32-bit process)
'   pointers    = Long   (32-bit process)
'
' Keep all names identical to their C counterparts. Do not shadow them with
' local variables in translated code.
'===============================================================================
Option Explicit

'--- version ------------------------------------------------------------------
Public Const LUA_VERSION_MAJOR As String = "5"
Public Const LUA_VERSION_MINOR As String = "4"
Public Const LUA_VERSION_RELEASE As String = "8"
Public Const LUA_VERSION_NUM As Long = 504
Public Const LUA_VERSION_RELEASE_NUM As Long = 50408
Public Const LUA_VERSION As String = "Lua 5.4"
Public Const LUA_RELEASE As String = "Lua 5.4.8"
Public Const LUA_COPYRIGHT As String = "Lua 5.4.8  Copyright (C) 1994-2025 Lua.org, PUC-Rio"
Public Const LUA_AUTHORS As String = "R. Ierusalimschy, L. H. de Figueiredo, W. Celes"

' LUA_SIGNATURE contains an ESC character, which cannot be written as a VB6
' Const expression. ConfInit() sets it once at startup.
Public LUA_SIGNATURE As String

'--- option for multiple returns -------------------------------------------------
Public Const LUA_MULTRET As Long = -1

'--- pseudo-indices --------------------------------------------------------------
' LUA_REGISTRYINDEX = -LUAI_MAXSTACK - 1000
Public Const LUA_REGISTRYINDEX As Long = -1001000

'--- thread status ---------------------------------------------------------------
Public Const LUA_OK As Long = 0
Public Const LUA_YIELD As Long = 1
Public Const LUA_ERRRUN As Long = 2
Public Const LUA_ERRSYNTAX As Long = 3
Public Const LUA_ERRMEM As Long = 4
Public Const LUA_ERRERR As Long = 5
Public Const LUA_ERRFILE As Long = 6          ' lauxlib.h

'--- basic types -----------------------------------------------------------------
Public Const LUA_TNONE As Long = -1
Public Const LUA_TNIL As Long = 0
Public Const LUA_TBOOLEAN As Long = 1
Public Const LUA_TLIGHTUSERDATA As Long = 2
Public Const LUA_TNUMBER As Long = 3
Public Const LUA_TSTRING As Long = 4
Public Const LUA_TTABLE As Long = 5
Public Const LUA_TFUNCTION As Long = 6
Public Const LUA_TUSERDATA As Long = 7
Public Const LUA_TTHREAD As Long = 8
Public Const LUA_NUMTYPES As Long = 9

' Extra collectable types (lobject.h)
Public Const LUA_TUPVAL As Long = 9
Public Const LUA_TPROTO As Long = 10
Public Const LUA_TDEADKEY As Long = 11
Public Const LUA_TOTALTYPES As Long = 12
Public Const LUA_NUMTAGS As Long = LUA_NUMTYPES

'--- stack / registry ------------------------------------------------------------
Public Const LUA_MINSTACK As Long = 20
Public Const LUA_RIDX_MAINTHREAD As Long = 1
Public Const LUA_RIDX_GLOBALS As Long = 2
Public Const LUA_RIDX_LAST As Long = LUA_RIDX_GLOBALS

'--- arithmetic / comparison operations ------------------------------------------
Public Const LUA_OPADD As Long = 0
Public Const LUA_OPSUB As Long = 1
Public Const LUA_OPMUL As Long = 2
Public Const LUA_OPMOD As Long = 3
Public Const LUA_OPPOW As Long = 4
Public Const LUA_OPDIV As Long = 5
Public Const LUA_OPIDIV As Long = 6
Public Const LUA_OPBAND As Long = 7
Public Const LUA_OPBOR As Long = 8
Public Const LUA_OPBXOR As Long = 9
Public Const LUA_OPSHL As Long = 10
Public Const LUA_OPSHR As Long = 11
Public Const LUA_OPUNM As Long = 12
Public Const LUA_OPBNOT As Long = 13

Public Const LUA_OPEQ As Long = 0
Public Const LUA_OPLT As Long = 1
Public Const LUA_OPLE As Long = 2

'--- garbage collector -----------------------------------------------------------
Public Const LUA_GCSTOP As Long = 0
Public Const LUA_GCRESTART As Long = 1
Public Const LUA_GCCOLLECT As Long = 2
Public Const LUA_GCCOUNT As Long = 3
Public Const LUA_GCCOUNTB As Long = 4
Public Const LUA_GCSTEP As Long = 5
Public Const LUA_GCSETPAUSE As Long = 6
Public Const LUA_GCSETSTEPMUL As Long = 7
Public Const LUA_GCISRUNNING As Long = 9
Public Const LUA_GCGEN As Long = 10
Public Const LUA_GCINC As Long = 11

Public Const KGC_INC As Long = 0
Public Const KGC_GEN As Long = 1

' gc states (lgc.h)
Public Const GCSpropagate As Long = 0
Public Const GCSenteratomic As Long = 1
Public Const GCSatomic As Long = 2
Public Const GCSswpallgc As Long = 3
Public Const GCSswpfinobj As Long = 4
Public Const GCSswptobefnz As Long = 5
Public Const GCSswpend As Long = 6
Public Const GCScallfin As Long = 7
Public Const GCSpause As Long = 8

'--- debug hooks -----------------------------------------------------------------
Public Const LUA_HOOKCALL As Long = 0
Public Const LUA_HOOKRET As Long = 1
Public Const LUA_HOOKLINE As Long = 2
Public Const LUA_HOOKCOUNT As Long = 3
Public Const LUA_HOOKTAILCALL As Long = 4

Public Const LUA_MASKCALL As Long = 1
Public Const LUA_MASKRET As Long = 2
Public Const LUA_MASKLINE As Long = 4
Public Const LUA_MASKCOUNT As Long = 8

'--- limits (llimits.h) ----------------------------------------------------------
Public Const LUAI_MAXSHORTLEN As Long = 40
Public Const MINSTRTABSIZE As Long = 128
Public Const STRCACHE_N As Long = 53
Public Const STRCACHE_M As Long = 2
Public Const LUA_MINBUFFER As Long = 32
Public Const LUAI_MAXCCALLS As Long = 200
Public Const LUAI_MAXSTACK As Long = 1000000
Public Const LUA_IDSIZE As Long = 60
Public Const LUA_EXTRASPACE As Long = 4
Public Const LUAL_BUFFERSIZE As Long = 512
Public Const MAXUPVAL As Long = 255
Public Const MAXMISS As Long = 10
Public Const CLOSEKTOP As Long = -1
Public Const EXTRA_STACK As Long = 5
Public Const BASIC_STACK_SIZE As Long = 40

' MAX_SIZET is 2^32-1 in C. VB6 Long can only hold 2^31-1 positively.
' Keep this value for overflow checks; use ULongToDouble() when a true
' unsigned comparison is required.
Public Const MAX_SIZET As Long = 2147483647
Public Const MAX_SIZE As Long = 2147483647
Public Const MAX_LUMEM As Long = 2147483647
Public Const MAX_LMEM As Long = 1073741823
Public Const MAX_INT As Long = 2147483647

' 32-bit integer profile.
Public Const LUA_MAXINTEGER As Long = 2147483647
Public Const LUA_MININTEGER As Long = &H80000000

'--- 64-bit lua_Integer limits ---------------------------------------------------
' 32-bit constants above are kept for the compatibility API/tests; the 64-bit
' engine uses these raw-Currency values.
Public Const LUA_MAXUNSIGNED As Double = 4294967295#

Public Const LUA_INTEGER_FRMLEN As String = "I64"
Public Const LUA_INTEGER_FMT As String = "%I64d"
Public Const LUA_NUMBER_FRMLEN As String = ""
Public Const LUA_NUMBER_FMT As String = "%.14g"

'--- auxiliary library -----------------------------------------------------------
Public Const LUA_GNAME As String = "_G"
Public Const LUA_LOADLIBNAME As String = "package"
Public Const LUA_COLIBNAME As String = "coroutine"
Public Const LUA_TABLIBNAME As String = "table"
Public Const LUA_IOLIBNAME As String = "io"
Public Const LUA_OSLIBNAME As String = "os"
Public Const LUA_STRLIBNAME As String = "string"
Public Const LUA_MATHLIBNAME As String = "math"
Public Const LUA_UTF8LIBNAME As String = "utf8"
Public Const LUA_DBLIBNAME As String = "debug"
Public Const LUA_LOADED_TABLE As String = "_LOADED"
Public Const LUA_PRELOAD_TABLE As String = "_PRELOAD"
Public Const LUA_FILEHANDLE As String = "FILE*"
Public Const LUAL_NUMSIZES As Long = 8 * 16 + 8   ' sizeof(lua_Integer)*16 + sizeof(lua_Number)

'--- stream / module path --------------------------------------------------------
Public Const LUA_DIRSEP As String = "\"
Public Const LUA_PATH_SEP As String = ";"
Public Const LUA_PATH_MARK As String = "?"
Public Const LUA_EXEC_DIR As String = "!"
Public Const LUA_IGMARK As String = "-"
Public Const EOZ As Long = -1

'--- initialisation --------------------------------------------------------------
' Call once before any other Lua function (from Sub Main / Class_Initialize).
Public Sub ConfInit()
    LUA_SIGNATURE = Chr$(27) & "Lua"
End Sub

' LUA_REGISTRYINDEX - i
Public Function lua_upvalueindex(ByVal i As Long) As Long
    lua_upvalueindex = LUA_REGISTRYINDEX - i
End Function

'--- 64-bit lua_Integer limits ------------------------------------
Public Function LUA_MAXINTEGER64() As Currency
    LUA_MAXINTEGER64 = I64From(-1, &H7FFFFFFF)
End Function

Public Function LUA_MININTEGER64() As Currency
    LUA_MININTEGER64 = I64From(0, &H80000000)
End Function
