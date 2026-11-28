Attribute VB_Name = "modDemo"
Option Explicit

'===============================================================================
' Lua 5.4.8 VB6 DLL - Breakout demo host.
'
' lua_newstate must be the first Lua call: it bootstraps the VB6 runtime
' inside the DLL. DemoInit does that before any other API entry point.
'
' The game itself (layout, physics, drawing commands, generated WAV sounds)
' lives in breakout.lua. VB6 only supplies canvas, keyboard, timing and
' sndPlaySound playback.
'===============================================================================

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal dst As Long, ByVal src As Long, ByVal n As Long)
Private Declare Function lstrlenA Lib "kernel32" (ByVal p As Long) As Long
Private Declare Function GetProcessHeap Lib "kernel32" () As Long
Private Declare Function HeapAlloc Lib "kernel32" (ByVal hHeap As Long, ByVal flags As Long, ByVal bytes As Long) As Long
Private Declare Function HeapReAlloc Lib "kernel32" (ByVal hHeap As Long, ByVal flags As Long, ByVal p As Long, ByVal bytes As Long) As Long
Private Declare Function HeapFree Lib "kernel32" (ByVal hHeap As Long, ByVal flags As Long, ByVal p As Long) As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal ms As Long)
Private Declare Function GetTickCount Lib "kernel32" () As Long
Private Declare Function GetModuleHandleA Lib "kernel32" (ByVal name As String) As Long
Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal procName As String) As Long
Private Declare Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Long
Private Declare Function sndPlaySoundA Lib "winmm.dll" (ByVal pszSound As Long, ByVal flags As Long) As Long

Private Const SND_ASYNC As Long = &H1
Private Const SND_NODEFAULT As Long = &H2
Private Const SND_FILENAME As Long = &H20000

Public gL As Long
Public gLog As String
Public gQuit As Boolean
Public gFrameLimit As Long
Public gFrameCount As Long
Private gHeap As Long
Private gErrRef As Long
Private gHookCount As Long
Private gWarnCount As Long
Private gDump() As Byte
Private gDumpLen As Long
Private gDumpPos As Long

'--- lifecycle -----------------------------------------------------------------
Public Sub Main()
    If Not DemoInit() Then
        MsgBox "Could not create the Lua state." & vbCrLf & vbCrLf & _
               "Build the 32-bit DLL (Build.ps1 -Profile 32dll) and copy" & vbCrLf & _
               "32bit\LUA.DLL next to LuaDemo.exe.", vbCritical, "Lua VB6 Demo"
        Exit Sub
    End If

    RunApiChecks

    If InStr(1, Command$, "--check", vbTextCompare) > 0 Then
        WriteOutput App.Path & "\demo_output.txt", gLog
        DemoShutdown
        Exit Sub
    End If

    If InStr(1, Command$, "--run", vbTextCompare) > 0 Or _
       InStr(1, Command$, "--autoplay", vbTextCompare) > 0 Then
        gFrameLimit = 300
        Form1.Show vbModeless
        RunGame
        Unload Form1
        WriteOutput App.Path & "\demo_output.txt", gLog
        DemoShutdown
        Exit Sub
    End If

    Form1.Show vbModal
    DemoShutdown
End Sub

Public Function DemoInit() As Boolean
    gHeap = GetProcessHeap()
    ' First Lua call: initializes the VB6 runtime inside the DLL and creates
    ' the state with our allocator.
    gL = lua_newstate(AddressOf DemoAlloc, 0)
    If gL = 0 Then Exit Function

    OpenLibs
    RegisterHostApi

    lua_pushvbclosure gL, AddressOf VbErrorHandler, 0
    gErrRef = luaL_ref(gL, LUA_REGISTRYINDEX)
    DemoInit = True
End Function

Public Sub DemoShutdown()
    If gL <> 0 Then
        If gErrRef <> 0 Then luaL_unref gL, LUA_REGISTRYINDEX, gErrRef
        lua_close gL
    End If
    gL = 0
End Sub

Public Function DemoAlloc(ByVal ud As Long, ByVal ptr As Long, ByVal osize As Long, ByVal nsize As Long) As Long
    If nsize = 0 Then
        If ptr <> 0 Then HeapFree gHeap, 0, ptr
        DemoAlloc = 0
    ElseIf ptr = 0 Then
        DemoAlloc = HeapAlloc(gHeap, 0, nsize)
    Else
        DemoAlloc = HeapReAlloc(gHeap, 0, ptr, nsize)
    End If
End Function

'--- libraries -----------------------------------------------------------------
Private Sub OpenLibs()
    Dim h As Long

    h = GetModuleHandleA("LUA.DLL")
    If h = 0 Then
        luaL_openlibs gL
        Exit Sub
    End If
    If GetProcAddress(h, "luaopen_base") = 0 Then
        luaL_openlibs gL
        Exit Sub
    End If

    OpenLib h, "luaopen_base", "_G"
    OpenLib h, "luaopen_package", "package"
    OpenLib h, "luaopen_coroutine", "coroutine"
    OpenLib h, "luaopen_table", "table"
    OpenLib h, "luaopen_io", "io"
    OpenLib h, "luaopen_os", "os"
    OpenLib h, "luaopen_string", "string"
    OpenLib h, "luaopen_math", "math"
    OpenLib h, "luaopen_utf8", "utf8"
    OpenLib h, "luaopen_debug", "debug"
    lua_settop gL, 0
End Sub

Private Sub OpenLib(ByVal h As Long, ByVal procName As String, ByVal modName As String)
    Dim p As Long
    Dim b() As Byte

    p = GetProcAddress(h, procName)
    If p = 0 Then Exit Sub
    b = AnsiBytes(modName)
    luaL_requiref gL, VarPtr(b(0)), p, 1
    lua_settop gL, 0
End Sub

'--- host API registration -----------------------------------------------------
Private Sub RegisterHostApi()
    Reg "vb_width", AddressOf VbWidth
    Reg "vb_height", AddressOf VbHeight
    Reg "vb_clear", AddressOf VbClear
    Reg "vb_fillrect", AddressOf VbFillRect
    Reg "vb_rect", AddressOf VbRect
    Reg "vb_text", AddressOf VbText
    Reg "vb_key", AddressOf VbKey
    Reg "vb_frame", AddressOf VbFrame
    Reg "vb_quit", AddressOf VbQuit
    Reg "vb_play", AddressOf VbPlay
    Reg "vb_appdir", AddressOf VbAppDir
    Reg "vb_log", AddressOf VbLog
    Reg "vb_fail", AddressOf VbFail
    Reg "vb_tostring", AddressOf VbToString
    Reg "vb_gsub", AddressOf VbGsub
    Reg "vb_where", AddressOf VbWhere
    Reg "vb_time", AddressOf VbTime
End Sub

Private Sub Reg(ByVal name As String, ByVal fn As Long)
    Dim b() As Byte

    b = AnsiBytes(name)
    lua_pushvbclosure gL, fn, 0
    lua_setglobal gL, VarPtr(b(0))
    lua_settop gL, 0
End Sub

'--- game runner ---------------------------------------------------------------
Public Function RunGame() As Boolean
    Dim b() As Byte
    Dim path As String
    Dim st As Long

    If gL = 0 Then Exit Function
    gQuit = False
    gFrameCount = 0
    lua_settop gL, 0

    ' Message handler at index 1, game chunk at index 2.
    lua_rawgeti gL, LUA_REGISTRYINDEX, gErrRef
    path = App.Path & "\breakout.lua"
    b = AnsiBytes(path)
    st = luaL_loadfilex(gL, VarPtr(b(0)), 0)
    If st <> 0 Then
        LogLine "load error: " & LuaString(gL, -1)
        lua_settop gL, 0
        Exit Function
    End If

    st = lua_pcallk(gL, 0, 1, 1, 0, 0)
    If st <> 0 Then
        LogLine "game error " & CStr(st) & ": " & LuaString(gL, -1)
        lua_settop gL, 0
        Exit Function
    End If

    LogLine "game result: " & LuaString(gL, -1)
    lua_settop gL, 0
    RunGame = True
End Function

'--- drawing / input / sound ---------------------------------------------------
Public Function VbWidth(ByVal L As Long) As Long
    lua_pushinteger L, Form1.picGame.ScaleWidth
    VbWidth = 1
End Function

Public Function VbHeight(ByVal L As Long) As Long
    lua_pushinteger L, Form1.picGame.ScaleHeight
    VbHeight = 1
End Function

Public Function VbClear(ByVal L As Long) As Long
    Dim c As Long

    c = luaL_checkinteger(L, 1)
    Form1.picGame.BackColor = c
    Form1.picGame.Cls
    VbClear = 0
End Function

Public Function VbFillRect(ByVal L As Long) As Long
    Dim x As Long, y As Long, w As Long, h As Long, c As Long

    x = CLng(luaL_checknumber(L, 1))
    y = CLng(luaL_checknumber(L, 2))
    w = CLng(luaL_checknumber(L, 3))
    h = CLng(luaL_checknumber(L, 4))
    c = luaL_optinteger(L, 5, &HFFFFFF)
    If w < 1 Then w = 1
    If h < 1 Then h = 1
    Form1.picGame.Line (x, y)-(x + w - 1, y + h - 1), c, BF
    VbFillRect = 0
End Function

Public Function VbRect(ByVal L As Long) As Long
    Dim x As Long, y As Long, w As Long, h As Long, c As Long

    x = CLng(luaL_checknumber(L, 1))
    y = CLng(luaL_checknumber(L, 2))
    w = CLng(luaL_checknumber(L, 3))
    h = CLng(luaL_checknumber(L, 4))
    c = luaL_optinteger(L, 5, &HFFFFFF)
    If w < 1 Then w = 1
    If h < 1 Then h = 1
    Form1.picGame.Line (x, y)-(x + w - 1, y + h - 1), c, B
    VbRect = 0
End Function

Public Function VbText(ByVal L As Long) As Long
    Dim x As Long, y As Long, c As Long
    Dim n As Long
    Dim s As String

    x = CLng(luaL_checknumber(L, 1))
    y = CLng(luaL_checknumber(L, 2))
    s = LuaString(L, 3)
    c = luaL_optinteger(L, 4, &HFFFFFF)
    Form1.picGame.CurrentX = x
    Form1.picGame.CurrentY = y
    Form1.picGame.ForeColor = c
    Form1.picGame.Print s;
    VbText = 0
End Function

Public Function VbKey(ByVal L As Long) As Long
    Dim vk As Long

    vk = luaL_checkinteger(L, 1)
    If (GetAsyncKeyState(vk) And &H8000&) <> 0 Then
        lua_pushboolean L, 1
    Else
        lua_pushboolean L, 0
    End If
    VbKey = 1
End Function

Public Function VbFrame(ByVal L As Long) As Long
    DoEvents
    If gQuit Then
        lua_pushboolean L, 0
        VbFrame = 1
        Exit Function
    End If
    If gFrameLimit > 0 Then
        gFrameCount = gFrameCount + 1
        If gFrameCount >= gFrameLimit Then
            lua_pushboolean L, 0
            VbFrame = 1
            Exit Function
        End If
    End If
    Sleep 8
    lua_pushboolean L, 1
    VbFrame = 1
End Function

Public Function VbQuit(ByVal L As Long) As Long
    If gQuit Then
        lua_pushboolean L, 1
    Else
        lua_pushboolean L, 0
    End If
    VbQuit = 1
End Function

Public Function VbPlay(ByVal L As Long) As Long
    Dim s As String
    Dim b() As Byte
    Dim r As Long
    Dim n As Long
    Dim p As Long

    p = luaL_optlstring(L, 1, 0, n)
    If p = 0 Or n = 0 Then
        lua_pushboolean L, 0
        VbPlay = 1
        Exit Function
    End If
    s = LuaString(L, 1)
    b = AnsiBytes(s)
    r = sndPlaySoundA(VarPtr(b(0)), SND_ASYNC Or SND_FILENAME Or SND_NODEFAULT)
    If r <> 0 Then lua_pushboolean L, 1 Else lua_pushboolean L, 0
    VbPlay = 1
End Function

Public Function VbAppDir(ByVal L As Long) As Long
    Dim b() As Byte

    b = AnsiBytes(App.Path)
    lua_pushlstring L, VarPtr(b(0)), Len(App.Path)
    VbAppDir = 1
End Function

Public Function VbLog(ByVal L As Long) As Long
    Dim n As Long
    Dim p As Long

    p = luaL_checklstring(L, 1, n)
    If p <> 0 And n > 0 Then LogLine "lua: " & LuaString(L, 1)
    VbLog = 0
End Function

Public Function VbFail(ByVal L As Long) As Long
    Dim s As String
    Dim b() As Byte

    s = LuaString(L, 1)
    b = AnsiBytes(s)
    lua_pushstring L, VarPtr(b(0))
    lua_error L
    VbFail = 0
End Function

Public Function VbToString(ByVal L As Long) As Long
    Dim n As Long

    luaL_tolstring L, 1, n
    VbToString = 1
End Function

Public Function VbGsub(ByVal L As Long) As Long
    Dim b1() As Byte, b2() As Byte, b3() As Byte

    b1 = AnsiBytes(LuaString(L, 1))
    b2 = AnsiBytes(LuaString(L, 2))
    b3 = AnsiBytes(LuaString(L, 3))
    luaL_gsub L, VarPtr(b1(0)), VarPtr(b2(0)), VarPtr(b3(0))
    VbGsub = 1
End Function

Public Function VbWhere(ByVal L As Long) As Long
    luaL_where L, 1
    VbWhere = 1
End Function

Public Function VbTime(ByVal L As Long) As Long
    lua_pushinteger L, GetTickCount()
    VbTime = 1
End Function

Public Function VbErrorHandler(ByVal L As Long) As Long
    Dim s As String
    Dim b() As Byte

    s = LuaString(L, 1)
    b = AnsiBytes(s)
    luaL_traceback L, L, VarPtr(b(0)), 1
    VbErrorHandler = 1
End Function

'--- API coverage checks -------------------------------------------------------
Public Sub RunApiChecks()
    LogLine "API checks:"
    ApiVersionAndStack
    ApiTables
    ApiDumpLoad
    ApiCoroutine
    ApiHooks
    ApiUserdata
    ApiAuxStrings
    lua_settop gL, 0
    LogLine "API checks done; stack=" & CStr(lua_gettop(gL))
End Sub

Private Sub ApiVersionAndStack()
    Dim b() As Byte
    Dim ud As Long
    Dim af As Long
    Dim p As Long
    Dim h As Long
    Dim d As Double
    Dim isnum As Long

    LogLine "  version=" & CStr(lua_version(gL)) & " watermark=" & CStringA(lua_watermark())
    LogLine "  top=" & CStr(lua_gettop(gL)) & " status=" & CStr(lua_status(gL)) & _
            " gc_kb=" & CStr(lua_gc(gL, LUA_GCCOUNT, 0, 0, 0))
    LogLine "  checkstack=" & CStr(lua_checkstack(gL, 10)) & _
            " absindex(-1)=" & CStr(lua_absindex(gL, -1))

    lua_pushnil gL
    ApiLogType "nil"
    lua_pushboolean gL, 1
    ApiLogType "boolean"
    lua_pushinteger gL, 42
    ApiLogType "integer"
    lua_pushnumber gL, 4.5
    ApiLogType "number"
    b = AnsiBytes("text")
    lua_pushstring gL, VarPtr(b(0))
    ApiLogType "string"
    lua_pushlightuserdata gL, VarPtr(b(0))
    ApiLogType "lightuserdata"
    p = lua_pushthread(gL)
    ApiLogType "thread"

    af = lua_getallocf(gL, ud)
    lua_setallocf gL, af, ud
    LogLine "  allocf=" & CStr(af <> 0)

    b = AnsiBytes("demo_sub")
    p = luaL_getsubtable(gL, LUA_REGISTRYINDEX, VarPtr(b(0)))
    LogLine "  subtable type=" & CStr(lua_type(gL, -1))
    lua_settop gL, 0

    h = GetModuleHandleA("LUA.DLL")
    p = GetProcAddress(h, "luaopen_base")
    If p <> 0 Then
        lua_pushcclosure gL, p, 0
        LogLine "  cclosure isc=" & CStr(lua_iscfunction(gL, -1)) & _
                " ptr=" & CStr(lua_tocfunction(gL, -1) = p)
        lua_settop gL, -2
    End If

    p = lua_pushthread(gL)
    LogLine "  thread=" & CStr(lua_tothread(gL, -1) <> 0) & _
            " yieldable=" & CStr(lua_isyieldable(gL))
    lua_settop gL, -2

    p = lua_newuserdatauv(gL, 4, 0)
    LogLine "  userdata ptr=" & CStr(p <> 0) & " test=" & _
            CStr(lua_touserdata(gL, -1) = p) & " is=" & CStr(lua_isuserdata(gL, -1))
    lua_settop gL, -2

    b = AnsiBytes("pointer")
    lua_pushstring gL, VarPtr(b(0))
    LogLine "  topointer=" & CStr(lua_topointer(gL, -1) <> 0)
    lua_settop gL, -2

    lua_pushnumber gL, 4.5
    d = lua_tonumberx(gL, -1, isnum)
    LogLine "  tonumber=" & CStr(d) & " bool=" & CStr(lua_toboolean(gL, -1))
    lua_settop gL, -2

    gWarnCount = 0
    lua_setwarnf gL, AddressOf LuaWarn, 0
    b = AnsiBytes("warning check")
    lua_warning gL, VarPtr(b(0)), 0
    lua_setwarnf gL, 0, 0
    LogLine "  warning fired=" & CStr(gWarnCount)

    lua_settop gL, 0
End Sub

Private Sub ApiLogType(ByVal label As String)
    Dim tp As Long

    tp = lua_type(gL, -1)
    LogLine "  push " & label & ": type=" & CStr(tp) & " " & _
            CStringA(lua_typename(gL, tp)) & " isnum=" & CStr(lua_isnumber(gL, -1)) & _
            " isstr=" & CStr(lua_isstring(gL, -1))
    lua_settop gL, -2
End Sub

Private Sub ApiTables()
    Dim base As Long
    Dim b() As Byte
    Dim isnum As Long
    Dim v As Long
    Dim n As Long
    Dim lenv As Long
    Dim ltv As Long
    Dim cnt As Long
    Dim s As String
    Dim nameV As String
    Dim rawV As Long
    Dim mt As Long
    Dim globV As Long
    Dim raq As Long

    base = lua_gettop(gL)
    lua_createtable gL, 0, 4

    b = AnsiBytes("name")
    lua_pushstring gL, VarPtr(b(0))
    lua_setfield gL, -2, VarPtr(b(0))
    lua_pushinteger gL, 7
    lua_rawseti gL, -2, 1
    lua_pushinteger gL, 9
    lua_rawseti gL, -2, 2
    lua_pushinteger gL, 11
    lua_seti gL, -2, 3

    lua_geti gL, -1, 3
    v = lua_tointegerx(gL, -1, isnum)
    lua_settop gL, -2

    b = AnsiBytes("name")
    lua_getfield gL, -1, VarPtr(b(0))
    nameV = LuaString(gL, -1)
    lua_settop gL, -2

    b = AnsiBytes("name")
    lua_pushstring gL, VarPtr(b(0))
    lua_gettable gL, -2
    lua_settop gL, -2

    b = AnsiBytes("extra")
    lua_pushstring gL, VarPtr(b(0))
    lua_pushinteger gL, 5
    lua_settable gL, -3

    b = AnsiBytes("raw")
    lua_pushstring gL, VarPtr(b(0))
    lua_pushinteger gL, 6
    lua_rawset gL, -3

    b = AnsiBytes("raw")
    lua_pushstring gL, VarPtr(b(0))
    lua_rawget gL, -2
    rawV = lua_tointegerx(gL, -1, isnum)
    lua_settop gL, -2

    lua_createtable gL, 0, 0
    lua_setmetatable gL, -2
    mt = lua_getmetatable(gL, -1)
    lua_settop gL, -2

    lua_len gL, -1
    n = lua_tointegerx(gL, -1, isnum)
    lua_settop gL, -2
    lenv = luaL_len(gL, -1)

    lua_pushnil gL
    Do While lua_next(gL, base + 1) <> 0
        cnt = cnt + 1
        lua_settop gL, base + 2
    Loop

    lua_pushinteger gL, 1
    lua_pushinteger gL, 2
    lua_arith gL, LUA_OPADD
    v = lua_tointegerx(gL, -1, isnum)
    lua_settop gL, -2

    lua_pushinteger gL, 1
    lua_pushinteger gL, 2
    ltv = lua_compare(gL, -2, -1, LUA_OPLT)
    lua_settop gL, -3

    b = AnsiBytes("a")
    lua_pushstring gL, VarPtr(b(0))
    b = AnsiBytes("b")
    lua_pushstring gL, VarPtr(b(0))
    lua_concat gL, 2
    s = LuaString(gL, -1)
    lua_settop gL, -2

    b = AnsiBytes("_api_global")
    lua_pushinteger gL, 99
    lua_setglobal gL, VarPtr(b(0))
    lua_getglobal gL, VarPtr(b(0))
    globV = lua_tointegerx(gL, -1, isnum)
    lua_settop gL, -2

    lua_pushinteger gL, 5
    lua_pushinteger gL, 5
    raq = lua_rawequal(gL, -2, -1)
    lua_settop gL, -3

    lua_settop gL, base
    LogLine "  table: name=" & nameV & " len=" & CStr(lenv) & _
            " raw=" & CStr(rawV) & " mt=" & CStr(mt) & " entries=" & CStr(cnt) & _
            " arith=" & CStr(v) & " lt=" & CStr(ltv) & " concat=" & s & _
            " global=" & CStr(globV) & " raweq=" & CStr(raq)
End Sub

Private Sub ApiDumpLoad()
    Dim b() As Byte
    Dim st As Long
    Dim isnum As Long
    Dim v As Long

    gDumpLen = 0
    gDumpPos = 0
    ReDim gDump(0 To 1023)

    b = AnsiBytes("return 6 * 7")
    st = luaL_loadstring(gL, VarPtr(b(0)))
    If st = 0 Then st = lua_dump(gL, AddressOf DumpWriter, 0, 0)
    lua_settop gL, 0
    If st <> 0 Then
        LogLine "  dump failed: " & CStr(st)
        Exit Sub
    End If

    b = AnsiBytes("dumped")
    st = lua_load(gL, AddressOf LoadReader, 0, VarPtr(b(0)), 0)
    If st = 0 Then st = lua_pcallk(gL, 0, 1, 0, 0, 0)
    If st <> 0 Then
        LogLine "  load failed: " & LuaString(gL, -1)
        lua_settop gL, 0
        Exit Sub
    End If
    v = lua_tointegerx(gL, -1, isnum)
    lua_settop gL, 0
    LogLine "  dump/load: " & CStr(gDumpLen) & " bytes -> " & CStr(v)
End Sub

Private Sub ApiCoroutine()
    Dim b() As Byte
    Dim st As Long
    Dim th As Long
    Dim nres As Long
    Dim isnum As Long
    Dim y1 As Long
    Dim y2 As Long

    b = AnsiBytes("return function(a) local b = coroutine.yield(a + 1); return b + 2 end")
    st = luaL_loadstring(gL, VarPtr(b(0)))
    If st = 0 Then st = lua_pcallk(gL, 0, 1, 0, 0, 0)
    If st <> 0 Then
        LogLine "  coroutine load failed"
        lua_settop gL, 0
        Exit Sub
    End If

    lua_pushvalue gL, -1
    th = lua_newthread(gL)
    lua_pushvalue gL, -2
    lua_xmove gL, th, 1
    lua_pushinteger gL, 10
    lua_xmove gL, th, 1
    st = lua_resume(th, gL, 1, nres)
    y1 = lua_tointegerx(th, -1, isnum)
    lua_pushinteger gL, 20
    lua_xmove gL, th, 1
    st = lua_resume(th, gL, 1, nres)
    y2 = lua_tointegerx(th, -1, isnum)
    LogLine "  coroutine: yield=" & CStr(y1) & " final=" & CStr(y2) & _
            " status=" & CStr(lua_status(th))
    lua_settop gL, 0
End Sub

Private Sub ApiHooks()
    Dim b() As Byte
    Dim st As Long
    Dim mask As Long
    Dim cnt As Long

    gHookCount = 0
    lua_sethook gL, AddressOf LuaHook, LUA_MASKCOUNT, 100

    b = AnsiBytes("local s = 0 for i = 1, 20000 do s = s + i end return s")
    st = luaL_loadstring(gL, VarPtr(b(0)))
    If st = 0 Then st = lua_pcallk(gL, 0, 1, 0, 0, 0)
    lua_settop gL, 0

    mask = lua_gethookmask(gL)
    cnt = lua_gethookcount(gL)
    lua_sethook gL, 0, 0, 0
    LogLine "  hooks: fired=" & CStr(gHookCount) & " mask=" & CStr(mask) & _
            " count=" & CStr(cnt) & " get=" & CStr(lua_gethook(gL))
End Sub

Private Sub ApiUserdata()
    Dim p As Long
    Dim q As Long
    Dim r As Long
    Dim b() As Byte
    Dim s As String
    Dim v As Long
    Dim tp As Long

    p = lua_newuserdatauv(gL, 8, 1)
    v = 1234
    CopyMemory ByVal p, ByVal VarPtr(v), 4

    b = AnsiBytes("LuaDemo.Game")
    luaL_newmetatable gL, VarPtr(b(0))
    b = AnsiBytes("LuaDemo.Game")
    lua_pushstring gL, VarPtr(b(0))
    b = AnsiBytes("__name")
    lua_setfield gL, -2, VarPtr(b(0))
    lua_settop gL, -2

    b = AnsiBytes("LuaDemo.Game")
    luaL_setmetatable gL, VarPtr(b(0))
    q = luaL_testudata(gL, -1, VarPtr(b(0)))
    r = luaL_checkudata(gL, -1, VarPtr(b(0)))

    b = AnsiBytes("uv")
    lua_pushstring gL, VarPtr(b(0))
    lua_setiuservalue gL, -2, 1
    lua_getiuservalue gL, -1, 1
    s = LuaString(gL, -1)
    lua_settop gL, -2

    tp = lua_type(gL, -1)
    b = AnsiBytes("__name")
    luaL_getmetafield gL, -1, VarPtr(b(0))
    s = s & "/" & LuaString(gL, -1)
    lua_settop gL, 0

    LogLine "  userdata: match=" & CStr((p = q) And (p = r)) & " uv=" & s & _
            " type=" & CStringA(lua_typename(gL, tp))
End Sub

Private Sub ApiAuxStrings()
    Dim b1() As Byte, b2() As Byte, b3() As Byte
    Dim n As Long
    Dim s As String

    lua_createtable gL, 0, 0
    luaL_tolstring gL, -1, n
    s = LuaString(gL, -1)
    lua_settop gL, -2

    b1 = AnsiBytes("a-b-c")
    b2 = AnsiBytes("-")
    b3 = AnsiBytes("+")
    luaL_gsub gL, VarPtr(b1(0)), VarPtr(b2(0)), VarPtr(b3(0))
    s = s & " gsub=" & LuaString(gL, -1)
    lua_settop gL, -2

    luaL_where gL, 1
    s = s & " where=" & LuaString(gL, -1)
    lua_settop gL, 0
    LogLine "  aux: " & s
End Sub

'--- dump/load callbacks -------------------------------------------------------
Public Function DumpWriter(ByVal L As Long, ByVal p As Long, ByVal sz As Long, ByVal ud As Long) As Long
    If gDumpLen + sz > UBound(gDump) Then
        ReDim Preserve gDump(0 To (gDumpLen + sz) * 2)
    End If
    CopyMemory ByVal VarPtr(gDump(gDumpLen)), ByVal p, sz
    gDumpLen = gDumpLen + sz
    DumpWriter = 0
End Function

Public Function LoadReader(ByVal L As Long, ByVal ud As Long, ByVal szPtr As Long) As Long
    Dim remain As Long
    Dim n As Long
    Dim addr As Long

    remain = gDumpLen - gDumpPos
    If remain <= 0 Then
        n = 0
        CopyMemory ByVal szPtr, ByVal VarPtr(n), 4
        LoadReader = 0
        Exit Function
    End If
    n = remain
    CopyMemory ByVal szPtr, ByVal VarPtr(n), 4
    addr = VarPtr(gDump(gDumpPos))
    gDumpPos = gDumpPos + remain
    LoadReader = addr
End Function

Public Sub LuaHook(ByVal L As Long, ByVal ar As Long)
    gHookCount = gHookCount + 1
End Sub

Public Sub LuaWarn(ByVal ud As Long, ByVal msg As Long, ByVal tocont As Long)
    gWarnCount = gWarnCount + 1
End Sub

'--- helpers -------------------------------------------------------------------
Public Function LuaString(ByVal L As Long, ByVal idx As Long) As String
    Dim p As Long
    Dim n As Long
    Dim b() As Byte

    p = lua_tolstring(L, idx, n)
    If p = 0 Or n <= 0 Then Exit Function
    ReDim b(0 To n - 1)
    CopyMemory ByVal VarPtr(b(0)), ByVal p, n
    LuaString = StrConv(b, vbUnicode)
End Function

Public Function AnsiBytes(ByVal s As String) As Byte()
    Dim b() As Byte
    Dim n As Long

    b = StrConv(s, vbFromUnicode)
    n = UBound(b)
    If n < 0 Then
        ReDim b(0 To 0)
        b(0) = 0
    Else
        ReDim Preserve b(0 To n + 1)
        b(n + 1) = 0
    End If
    AnsiBytes = b
End Function

Public Function CStringA(ByVal p As Long) As String
    Dim n As Long
    Dim b() As Byte

    If p = 0 Then Exit Function
    n = lstrlenA(p)
    If n <= 0 Then Exit Function
    ReDim b(0 To n - 1)
    CopyMemory ByVal VarPtr(b(0)), ByVal p, n
    CStringA = StrConv(b, vbUnicode)
End Function

Public Sub LogLine(ByVal s As String)
    gLog = gLog & s & vbCrLf
End Sub

Private Sub WriteOutput(ByVal path As String, ByVal text As String)
    Dim f As Integer

    f = FreeFile
    Open path For Output As #f
    Print #f, text;
    Close #f
End Sub
