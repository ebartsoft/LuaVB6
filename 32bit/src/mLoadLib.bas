Attribute VB_Name = "mLoadLib"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\loadlib.c (758 lines)
' Header : lualib.h
' Role   : package library, C module loading, searchers, require
' Status : COMPLETE (verified by TestLoadLib)
'
' Platform: Windows (LUA_DL_DLL). The dlfcn and fallback branches of
' lsys_unloadlib/lsys_load/lsys_sym are replaced by the single Windows
' implementation, since the port targets Win32.
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'
' Function checklist (source line, C name):
'   [x]  168  setprogdir
'   [x]  185  pusherror
'   [x]  195  lsys_unloadlib   (Windows branch)
'   [x]  200  lsys_load        (Windows branch)
'   [x]  208  lsys_sym         (Windows branch)
'   [x]  276  noenv
'   [x]  288  setpath
'   [x]  326  checkclib
'   [x]  340  addtoclib
'   [x]  354  gctm
'   [x]  381  lookforfunc
'   [x]  402  ll_loadlib
'   [x]  425  readable
'   [x]  438  getnextfilename
'   [x]  462  pusherrornotfound
'   [x]  472  searchpath
'   [x]  499  ll_searchpath
'   [x]  513  findfile
'   [x]  525  checkload
'   [x]  536  searcher_Lua
'   [x]  553  loadfunc
'   [x]  571  searcher_C
'   [x]  579  searcher_Croot
'   [x]  601  searcher_preload
'   [x]  615  findloader
'   [x]  648  ll_require
'   [x]  701  createsearcherstable
'   [x]  726  createclibstable
'   [x]  735  luaopen_package
'===============================================================================
Option Explicit

'--- constants -----------------------------------------------------------------
' LUA_DIRSEP / LUA_PATH_SEP / LUA_PATH_MARK / LUA_EXEC_DIR / LUA_IGMARK and the
' registry table names live in mConf. The rest are loadlib-private.

Private Const LUA_VERSUFFIX As String = "_5_4"
Private Const LUA_PATH_VAR As String = "LUA_PATH"
Private Const LUA_CPATH_VAR As String = "LUA_CPATH"

' Windows defaults (luaconf.h, _WIN32 branch).
Private Const LUA_PATH_DEFAULT As String = _
    "!\lua\?.lua;!\lua\?\init.lua;" & _
    "!\?.lua;!\?\init.lua;" & _
    "!\..\share\lua\5.4\?.lua;!\..\share\lua\5.4\?\init.lua;" & _
    ".\?.lua;.\?\init.lua"

Private Const LUA_CPATH_DEFAULT As String = _
    "!\?.dll;!\..\lib\lua\5.4\?.dll;!\loadall.dll;.\?.dll"

Private Const LUA_POF As String = "luaopen_"
Private Const LUA_OFSEP As String = "_"
Private Const LUA_LSUBSEP As String = "\"
Private Const LUA_CSUBSEP As String = "\"

Private Const CLIBS_NAME As String = "_CLIBS"
Private Const LIB_FAIL As String = "open"

Private Const ERRLIB As Long = 1
Private Const ERRFUNC As Long = 2

Private Const MAX_PATH_LD As Long = 260
Private Const FORMAT_MESSAGE_IGNORE_INSERTS As Long = &H200
Private Const FORMAT_MESSAGE_FROM_SYSTEM As Long = &H1000

'--- Win32 ---------------------------------------------------------------------
Private Declare Function LoadLibraryExA Lib "kernel32" (ByVal lpLibFileName As String, _
    ByVal hFile As Long, ByVal dwFlags As Long) As Long
Private Declare Function FreeLibrary Lib "kernel32" (ByVal hLibModule As Long) As Long
Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, _
    ByVal lpProcName As String) As Long
Private Declare Function GetModuleFileNameA Lib "kernel32" (ByVal hModule As Long, _
    ByVal lpFilename As Long, ByVal nSize As Long) As Long
Private Declare Function GetLastError Lib "kernel32" () As Long
Private Declare Function FormatMessageA Lib "kernel32" (ByVal dwFlags As Long, _
    ByVal lpSource As Long, ByVal dwMessageId As Long, ByVal dwLanguageId As Long, _
    ByVal lpBuffer As Long, ByVal nSize As Long, ByVal lpArguments As Long) As Long

'--- cached C-string literals --------------------------------------------------
' Hot literals used by searchpath/setpath are interned once and live for the
' process lifetime, so a luaL_error longjmp cannot leak them.
Private mDot As Long
Private mDirsep As Long
Private mSemiSemi As Long
Private mPathSepStr As Long
Private mPathMark As Long
Private mNewlineTab As Long
Private mNoFile As Long
Private mQuote As Long
Private mNoFileGsub As Long
Private mPreloadTag As Long
Private mUnderscore As Long
Private mLoadedTableStr As Long
Private mPreloadTableStr As Long
Private mClibsStr As Long
Private mGcStr As Long
Private mNoenvStr As Long
Private mReadMode As Long
Private mOpenStr As Long
Private mInitStr As Long
Private mSearchersStr As Long
Private mExecDirStr As Long

Private Function CachedPtr(ByRef slot As Long, ByVal s As String) As Long
    If slot = 0 Then slot = AllocCStringA(s)
    CachedPtr = slot
End Function

' loadlib.c:168  static void setprogdir (lua_State *L)
Private Sub setprogdir(ByVal L As Long)
    Dim buff As Long
    Dim n As Long
    Dim lb As Long
    Dim srcP As Long
    Dim patP As Long
    Dim nsize As Long

    nsize = MAX_PATH_LD + 1
    buff = MemAllocZero(nsize)
    n = GetModuleFileNameA(0, buff, nsize)
    If n = 0 Or n = nsize Then
        MemFree buff
        luaL_error L, "unable to get ModuleFileName"
        Exit Sub
    End If
    lb = crt_strrchr(buff, Asc("\"))
    If lb = 0 Then
        MemFree buff
        luaL_error L, "unable to get ModuleFileName"
        Exit Sub
    End If
    MemPutByte lb, 0                                  ' cut name on last '\'
    srcP = lua_tostring(L, -1)
    patP = CachedPtr(mExecDirStr, LUA_EXEC_DIR)
    luaL_gsub L, srcP, patP, buff
    lua_remove L, -2                                  ' remove original string
    MemFree buff
End Sub

' loadlib.c:185  static void pusherror (lua_State *L)
Private Sub pusherror(ByVal L As Long)
    Dim errorCode As Long
    Dim buffer As Long
    Dim n As Long

    errorCode = GetLastError()
    buffer = MemAllocZero(128)
    n = FormatMessageA(FORMAT_MESSAGE_IGNORE_INSERTS Or FORMAT_MESSAGE_FROM_SYSTEM, _
                       0, errorCode, 0, buffer, 128, 0)
    If n <> 0 Then
        lua_pushstring L, buffer
    Else
        luaO_pushfstring1 L, "system error %d" & Chr$(10), errorCode
    End If
    MemFree buffer
End Sub

' loadlib.c:195  static void lsys_unloadlib (void *lib)   [Windows]
Private Sub lsys_unloadlib(ByVal lib As Long)
    FreeLibrary lib
End Sub

' loadlib.c:200  static void *lsys_load (lua_State *L, const char *path,
'                                         int seeglb)       [Windows]
Private Function lsys_load(ByVal L As Long, ByVal pathP As Long, _
                           ByVal seeglb As Boolean) As Long
    Dim lib As Long
    lib = LoadLibraryExA(CStringA(pathP), 0, 0)       ' LUA_LLE_FLAGS = 0
    ' 'seeglb' is unused on Windows: symbols are global by default.
    If lib = 0 Then pusherror L
    lsys_load = lib
End Function

' loadlib.c:208  static lua_CFunction lsys_sym (lua_State *L, void *lib,
'                                               const char *sym)  [Windows]
Private Function lsys_sym(ByVal L As Long, ByVal lib As Long, ByVal symP As Long) As Long
    Dim f As Long
    f = GetProcAddress(lib, CStringA(symP))
    If f = 0 Then pusherror L
    lsys_sym = f
End Function

' loadlib.c:276  static int noenv (lua_State *L)
Private Function noenv(ByVal L As Long) As Long
    Dim b As Long
    lua_getfield L, LUA_REGISTRYINDEX, CachedPtr(mNoenvStr, "LUA_NOENV")
    b = lua_toboolean(L, -1)
    lua_pop L, 1
    noenv = b
End Function

' loadlib.c:288  static void setpath (lua_State *L, const char *fieldname,
'                                        const char *envname,
'                                        const char *dft)
Private Sub setpath(ByVal L As Long, ByVal fieldname As String, _
                    ByVal envname As String, ByVal dft As String)
    Dim nver As Long
    Dim pathP As Long
    Dim envP As Long
    Dim dftP As Long
    Dim dftmark As Long
    Dim sepP As Long
    Dim lenPath As Long
    Dim B As Long
    Dim fldP As Long

    nver = luaO_pushfstring2(L, "%s%s", envname, LUA_VERSUFFIX)
    envP = AllocCStringA(envname)
    pathP = crt_getenv(nver)                           ' try versioned name
    If pathP = 0 Then pathP = crt_getenv(envP)         ' try unversioned name
    MemFree envP
    dftP = AllocCStringA(dft)
    sepP = CachedPtr(mSemiSemi, ";;")

    If pathP = 0 Or noenv(L) <> 0 Then                 ' no environment variable?
        lua_pushstring L, dftP
    ElseIf crt_strstr(pathP, sepP) = 0 Then            ' no ';;' in path?
        lua_pushstring L, pathP
    Else
        dftmark = crt_strstr(pathP, sepP)
        lenPath = crt_strlen(pathP)
        B = MemAllocZero(LB_TOTAL_SIZE)
        luaL_buffinit L, B
        If pathP < dftmark Then                        ' prefix before ';;'?
            luaL_addlstring B, pathP, dftmark - pathP
            luaL_addchar B, Asc(LUA_PATH_SEP)
        End If
        luaL_addstring B, dftP                         ' add default
        If dftmark < pathP + lenPath - 2 Then          ' suffix after ';;'?
            luaL_addchar B, Asc(LUA_PATH_SEP)
            luaL_addlstring B, dftmark + 2, (pathP + lenPath - 2) - dftmark
        End If
        luaL_pushresult B
        MemFree B
    End If

    setprogdir L
    fldP = AllocCStringA(fieldname)
    lua_setfield L, -3, fldP                           ' package[fieldname]
    MemFree fldP
    lua_pop L, 1                                       ' pop versioned name
    MemFree dftP
End Sub

' loadlib.c:326  static void *checkclib (lua_State *L, const char *path)
Private Function checkclib(ByVal L As Long, ByVal pathP As Long) As Long
    Dim plib As Long
    lua_getfield L, LUA_REGISTRYINDEX, CachedPtr(mClibsStr, CLIBS_NAME)
    lua_getfield L, -1, pathP
    plib = lua_touserdata(L, -1)                       ' CLIBS[path]
    lua_pop L, 2
    checkclib = plib
End Function

' loadlib.c:340  static void addtoclib (lua_State *L, const char *path,
'                                         void *plib)
Private Sub addtoclib(ByVal L As Long, ByVal pathP As Long, ByVal plib As Long)
    Dim n As Long
    lua_getfield L, LUA_REGISTRYINDEX, CachedPtr(mClibsStr, CLIBS_NAME)
    lua_pushlightuserdata L, plib
    lua_pushvalue L, -1
    lua_setfield L, -3, pathP                          ' CLIBS[path] = plib
    n = luaL_len(L, -2) + 1
    lua_rawseti L, -2, n                               ' CLIBS[#CLIBS+1] = plib
    lua_pop L, 1                                       ' pop CLIBS table
End Sub

' loadlib.c:354  static int gctm (lua_State *L)
Private Function gctm(ByVal L As Long) As Long
    Dim n As Long
    n = luaL_len(L, 1)
    Do While n >= 1                                    ' reverse order
        lua_rawgeti L, 1, n
        lsys_unloadlib lua_touserdata(L, -1)
        lua_pop L, 1
        n = n - 1
    Loop
    gctm = 0
End Function

' loadlib.c:381  static int lookforfunc (lua_State *L, const char *path,
'                                          const char *sym)
Private Function lookforfunc(ByVal L As Long, ByVal pathP As Long, _
                             ByVal symP As Long) As Long
    Dim reg As Long
    Dim f As Long

    reg = checkclib(L, pathP)                          ' already loaded?
    If reg = 0 Then                                    ' must load library?
        reg = lsys_load(L, pathP, (MemGetByte(symP) = Asc("*")))
        If reg = 0 Then
            lookforfunc = ERRLIB
            Exit Function
        End If
        addtoclib L, pathP, reg
    End If
    If MemGetByte(symP) = Asc("*") Then                ' loading only?
        lua_pushboolean L, 1
        lookforfunc = 0
    Else
        f = lsys_sym(L, reg, symP)
        If f = 0 Then
            lookforfunc = ERRFUNC
            Exit Function
        End If
        lua_pushcfunction L, f
        lookforfunc = 0
    End If
End Function

' loadlib.c:402  static int ll_loadlib (lua_State *L)
Private Function ll_loadlib(ByVal L As Long) As Long
    Dim pathP As Long
    Dim initP As Long
    Dim stat As Long

    pathP = luaL_checkstring(L, 1)
    initP = luaL_checkstring(L, 2)
    stat = lookforfunc(L, pathP, initP)
    If stat = 0 Then
        ll_loadlib = 1                                 ' return loaded function
    Else
        lua_pushnil L                                  ' luaL_pushfail
        lua_insert L, -2
        If stat = ERRLIB Then
            lua_pushstring L, CachedPtr(mOpenStr, LIB_FAIL)
        Else
            lua_pushstring L, CachedPtr(mInitStr, "init")
        End If
        ll_loadlib = 3
    End If
End Function

' loadlib.c:425  static int readable (const char *filename)
Private Function readable(ByVal filenameP As Long) As Boolean
    Dim f As Long
    f = crt_fopen(filenameP, CachedPtr(mReadMode, "r"))
    If f = 0 Then Exit Function
    crt_fclose f
    readable = True
End Function

' loadlib.c:438  static const char *getnextfilename (char **path, char *end)
Private Function getnextfilename(ByVal pathPtr As Long, ByVal endP As Long) As Long
    Dim sep As Long
    Dim nameP As Long

    nameP = MemGetLong(pathPtr)
    If nameP = endP Then
        getnextfilename = 0                            ' no more names
        Exit Function
    ElseIf MemGetByte(nameP) = 0 Then                  ' from previous iteration?
        MemPutByte nameP, Asc(LUA_PATH_SEP)            ' restore separator
        nameP = nameP + 1
    End If
    sep = crt_strchr(nameP, Asc(LUA_PATH_SEP))
    If sep = 0 Then sep = endP                          ' name to the end
    MemPutByte sep, 0                                   ' finish file name
    MemPutLong pathPtr, sep
    getnextfilename = nameP
End Function

' loadlib.c:462  static void pusherrornotfound (lua_State *L, const char *path)
Private Sub pusherrornotfound(ByVal L As Long, ByVal pathP As Long)
    Dim B As Long
    B = MemAllocZero(LB_TOTAL_SIZE)
    luaL_buffinit L, B
    luaL_addstring B, CachedPtr(mNoFile, "no file '")
    luaL_addgsub B, pathP, CachedPtr(mPathSepStr, LUA_PATH_SEP), _
                 CachedPtr(mNoFileGsub, "'" & Chr$(10) & Chr$(9) & "no file '")
    luaL_addstring B, CachedPtr(mQuote, "'")
    luaL_pushresult B
    MemFree B
End Sub

' loadlib.c:472  static const char *searchpath (lua_State *L, const char *name,
'                                                 const char *path,
'                                                 const char *sep,
'                                                 const char *dirsep)
Private Function searchpath(ByVal L As Long, ByVal nameP As Long, _
                            ByVal pathP As Long, ByVal sepP As Long, _
                            ByVal dirsepP As Long) As Long
    Dim B As Long
    Dim cur As Long
    Dim endP As Long
    Dim filenameP As Long

    ' separator is non-empty and appears in 'name'?
    If MemGetByte(sepP) <> 0 Then
        If crt_strchr(nameP, MemGetByte(sepP)) <> 0 Then
            nameP = luaL_gsub(L, nameP, sepP, dirsepP)
        End If
    End If
    B = MemAllocZero(LB_TOTAL_SIZE)
    luaL_buffinit L, B
    luaL_addgsub B, pathP, CachedPtr(mPathMark, LUA_PATH_MARK), nameP
    luaL_addchar B, 0
    cur = luaL_buffaddr(B)
    endP = cur + luaL_bufflen(B) - 1
    Do
        filenameP = getnextfilename(VarPtr(cur), endP)
        If filenameP = 0 Then Exit Do
        If readable(filenameP) Then
            searchpath = lua_pushstring(L, filenameP)
            lua_remove L, -2                           ' drop buffer anchor
            MemFree B
            Exit Function
        End If
    Loop
    luaL_pushresult B
    MemFree B
    pusherrornotfound L, lua_tostring(L, -1)
    searchpath = 0
End Function

' loadlib.c:499  static int ll_searchpath (lua_State *L)
Private Function ll_searchpath(ByVal L As Long) As Long
    Dim f As Long
    f = searchpath(L, luaL_checkstring(L, 1), luaL_checkstring(L, 2), _
                   luaL_optstring(L, 3, CachedPtr(mDot, ".")), _
                   luaL_optstring(L, 4, CachedPtr(mDirsep, LUA_DIRSEP)))
    If f <> 0 Then
        ll_searchpath = 1
    Else
        lua_pushnil L                                  ' luaL_pushfail
        lua_insert L, -2
        ll_searchpath = 2
    End If
End Function

' loadlib.c:513  static const char *findfile (lua_State *L, const char *name,
'                                               const char *pname,
'                                               const char *dirsep)
Private Function findfile(ByVal L As Long, ByVal nameP As Long, _
                          ByVal pname As String, ByVal dirsepP As Long) As Long
    Dim pathP As Long
    Dim pnameP As Long

    pnameP = AllocCStringA(pname)
    lua_getfield L, lua_upvalueindex(1), pnameP
    MemFree pnameP
    pathP = lua_tostring(L, -1)
    If pathP = 0 Then
        findfile = luaL_error1(L, "'package.%s' must be a string", pname)
        Exit Function
    End If
    findfile = searchpath(L, nameP, pathP, CachedPtr(mDot, "."), dirsepP)
End Function

' loadlib.c:525  static int checkload (lua_State *L, int stat,
'                                        const char *filename)
Private Function checkload(ByVal L As Long, ByVal stat As Boolean, _
                           ByVal filenameP As Long) As Long
    If stat Then                                       ' loaded successfully?
        lua_pushstring L, filenameP                    ' 2nd argument to module
        checkload = 2
    Else
        checkload = luaL_error3(L, "error loading module '%s' from file '%s':" & _
                                   Chr$(10) & Chr$(9) & "%s", _
                                lua_tostring(L, 1), filenameP, lua_tostring(L, -1))
    End If
End Function

' loadlib.c:536  static int searcher_Lua (lua_State *L)
Private Function searcher_Lua(ByVal L As Long) As Long
    Dim nameP As Long
    Dim filenameP As Long
    nameP = luaL_checkstring(L, 1)
    filenameP = findfile(L, nameP, "path", CachedPtr(mDirsep, LUA_LSUBSEP))
    If filenameP = 0 Then
        searcher_Lua = 1                               ' not found in this path
        Exit Function
    End If
    searcher_Lua = checkload(L, (luaL_loadfile(L, filenameP) = LUA_OK), filenameP)
End Function

' loadlib.c:553  static int loadfunc (lua_State *L, const char *filename,
'                                            const char *modname)
Private Function loadfunc(ByVal L As Long, ByVal filenameP As Long, _
                          ByVal modnameP As Long) As Long
    Dim openfuncP As Long
    Dim mark As Long
    Dim stat As Long

    modnameP = luaL_gsub(L, modnameP, CachedPtr(mDot, "."), _
                         CachedPtr(mUnderscore, LUA_OFSEP))
    mark = crt_strchr(modnameP, Asc(LUA_IGMARK))
    If mark <> 0 Then
        openfuncP = lua_pushlstring(L, modnameP, mark - modnameP)
        openfuncP = luaO_pushfstring1(L, LUA_POF & "%s", openfuncP)
        stat = lookforfunc(L, filenameP, openfuncP)
        If stat <> ERRFUNC Then
            loadfunc = stat
            Exit Function
        End If
        modnameP = mark + 1                            ' try old-style name
    End If
    openfuncP = luaO_pushfstring1(L, LUA_POF & "%s", modnameP)
    loadfunc = lookforfunc(L, filenameP, openfuncP)
End Function

' loadlib.c:571  static int searcher_C (lua_State *L)
Private Function searcher_C(ByVal L As Long) As Long
    Dim nameP As Long
    Dim filenameP As Long
    nameP = luaL_checkstring(L, 1)
    filenameP = findfile(L, nameP, "cpath", CachedPtr(mDirsep, LUA_CSUBSEP))
    If filenameP = 0 Then
        searcher_C = 1                                 ' not found in this path
        Exit Function
    End If
    searcher_C = checkload(L, (loadfunc(L, filenameP, nameP) = 0), filenameP)
End Function

' loadlib.c:579  static int searcher_Croot (lua_State *L)
Private Function searcher_Croot(ByVal L As Long) As Long
    Dim nameP As Long
    Dim filenameP As Long
    Dim p As Long
    Dim stat As Long

    nameP = luaL_checkstring(L, 1)
    p = crt_strchr(nameP, Asc("."))
    If p = 0 Then
        searcher_Croot = 0                             ' is root
        Exit Function
    End If
    lua_pushlstring L, nameP, p - nameP
    filenameP = findfile(L, lua_tostring(L, -1), "cpath", CachedPtr(mDirsep, LUA_CSUBSEP))
    If filenameP = 0 Then
        searcher_Croot = 1                             ' root not found
        Exit Function
    End If
    stat = loadfunc(L, filenameP, nameP)
    If stat <> 0 Then
        If stat <> ERRFUNC Then
            searcher_Croot = checkload(L, False, filenameP)  ' real error
        Else
            luaO_pushfstring2 L, "no module '%s' in file '%s'", nameP, filenameP
            searcher_Croot = 1
        End If
        Exit Function
    End If
    lua_pushstring L, filenameP                        ' 2nd argument to module
    searcher_Croot = 2
End Function

' loadlib.c:601  static int searcher_preload (lua_State *L)
Private Function searcher_preload(ByVal L As Long) As Long
    Dim nameP As Long
    nameP = luaL_checkstring(L, 1)
    lua_getfield L, LUA_REGISTRYINDEX, CachedPtr(mPreloadTableStr, LUA_PRELOAD_TABLE)
    If lua_getfield(L, -1, nameP) = LUA_TNIL Then      ' not found?
        luaO_pushfstring1 L, "no field package.preload['%s']", nameP
        searcher_preload = 1
    Else
        lua_pushstring L, CachedPtr(mPreloadTag, ":preload:")
        searcher_preload = 2
    End If
End Function

' loadlib.c:615  static void findloader (lua_State *L, const char *name)
Private Sub findloader(ByVal L As Long, ByVal nameP As Long)
    Dim i As Long
    Dim msg As Long
    Dim n As Long

    If lua_getfield(L, lua_upvalueindex(1), _
                    CachedPtr(mSearchersStr, "searchers")) <> LUA_TTABLE Then
        luaL_error L, "'package.searchers' must be a table"
        Exit Sub
    End If
    msg = MemAllocZero(LB_TOTAL_SIZE)
    luaL_buffinit L, msg
    i = 1
    Do
        luaL_addstring msg, CachedPtr(mNewlineTab, Chr$(10) & Chr$(9))
        If lua_rawgeti(L, 3, i) = LUA_TNIL Then        ' no more searchers?
            lua_pop L, 1
            n = MemGetLong(msg + LB_N) - 2
            MemPutLong msg + LB_N, n                   ' buffsub
            luaL_pushresult msg
            MemFree msg
            luaL_error2 L, "module '%s' not found:%s", nameP, lua_tostring(L, -1)
            Exit Sub
        End If
        lua_pushstring L, nameP
        lua_call L, 1, 2                               ' call searcher
        If lua_isfunction(L, -2) <> 0 Then             ' found a loader?
            MemFree msg
            Exit Sub
        ElseIf lua_isstring(L, -2) <> 0 Then           ' error message?
            lua_pop L, 1                               ' remove extra return
            luaL_addvalue msg                          ' concatenate message
        Else
            lua_pop L, 2                               ' remove both returns
            n = MemGetLong(msg + LB_N) - 2
            MemPutLong msg + LB_N, n                   ' buffsub
        End If
        i = i + 1
    Loop
End Sub

' loadlib.c:648  static int ll_require (lua_State *L)
Private Function ll_require(ByVal L As Long) As Long
    Dim nameP As Long

    nameP = luaL_checkstring(L, 1)
    lua_settop L, 1                                    ' LOADED at index 2
    lua_getfield L, LUA_REGISTRYINDEX, CachedPtr(mLoadedTableStr, LUA_LOADED_TABLE)
    lua_getfield L, 2, nameP                           ' LOADED[name]
    If lua_toboolean(L, -1) <> 0 Then                  ' already loaded?
        ll_require = 1
        Exit Function
    End If
    lua_pop L, 1                                       ' remove getfield result
    findloader L, nameP
    lua_rotate L, -2, 1                                ' function <-> loader data
    lua_pushvalue L, 1                                 ' name: 1st argument
    lua_pushvalue L, -3                                ' loader data: 2nd argument
    lua_call L, 2, 1                                   ' run loader
    If lua_isnil(L, -1) = 0 Then                       ' non-nil return?
        lua_setfield L, 2, nameP                       ' LOADED[name] = value
    Else
        lua_pop L, 1                                   ' pop nil
    End If
    If lua_getfield(L, 2, nameP) = LUA_TNIL Then       ' module set no value?
        lua_pushboolean L, 1
        lua_copy L, -1, -2
        lua_setfield L, 2, nameP                       ' LOADED[name] = true
    End If
    lua_rotate L, -2, 1                                ' loader data <-> result
    ll_require = 2
End Function

' loadlib.c:701  static void createsearcherstable (lua_State *L)
Private Sub createsearcherstable(ByVal L As Long)
    Dim searchers(0 To 4) As Long
    Dim i As Long

    searchers(0) = FnPtr(AddressOf searcher_preload)
    searchers(1) = FnPtr(AddressOf searcher_Lua)
    searchers(2) = FnPtr(AddressOf searcher_C)
    searchers(3) = FnPtr(AddressOf searcher_Croot)
    searchers(4) = 0

    lua_createtable L, 4, 0
    i = 0
    Do While searchers(i) <> 0
        lua_pushvalue L, -2                            ' 'package' upvalue
        lua_pushcclosure L, searchers(i), 1
        lua_rawseti L, -2, i + 1
        i = i + 1
    Loop
    lua_setfield L, -2, CachedPtr(mSearchersStr, "searchers")
End Sub

' loadlib.c:726  static void createclibstable (lua_State *L)
Private Sub createclibstable(ByVal L As Long)
    luaL_getsubtable L, LUA_REGISTRYINDEX, CachedPtr(mClibsStr, CLIBS_NAME)
    lua_createtable L, 0, 1
    lua_pushcfunction L, FnPtr(AddressOf gctm)
    lua_setfield L, -2, CachedPtr(mGcStr, "__gc")
    lua_setmetatable L, -2
End Sub

' loadlib.c:735  LUAMOD_API int luaopen_package (lua_State *L)
Public Function luaopen_package(ByVal L As Long) As Long
    Dim pkFuncs(0 To 15) As Long
    Dim llFuncs(0 To 3) As Long
    Dim names(0 To 8) As Long
    Dim i As Long
    Dim k As Long
    Dim cfg As Long

    createclibstable L

    ' luaL_newlib(L, pk_funcs)
    names(0) = AllocCStringA("loadlib")
    names(1) = AllocCStringA("searchpath")
    names(2) = AllocCStringA("preload")
    names(3) = AllocCStringA("cpath")
    names(4) = AllocCStringA("path")
    names(5) = AllocCStringA("searchers")
    names(6) = AllocCStringA("loaded")
    names(7) = 0
    names(8) = 0
    pkFuncs(0) = names(0): pkFuncs(1) = FnPtr(AddressOf ll_loadlib)
    pkFuncs(2) = names(1): pkFuncs(3) = FnPtr(AddressOf ll_searchpath)
    pkFuncs(4) = names(2): pkFuncs(5) = 0
    pkFuncs(6) = names(3): pkFuncs(7) = 0
    pkFuncs(8) = names(4): pkFuncs(9) = 0
    pkFuncs(10) = names(5): pkFuncs(11) = 0
    pkFuncs(12) = names(6): pkFuncs(13) = 0
    pkFuncs(14) = 0: pkFuncs(15) = 0
    lua_createtable L, 0, 7
    luaL_setfuncs L, VarPtr(pkFuncs(0)), 0
    For i = 0 To 6
        MemFree names(i)
    Next i

    createsearcherstable L
    setpath L, "path", LUA_PATH_VAR, LUA_PATH_DEFAULT
    setpath L, "cpath", LUA_CPATH_VAR, LUA_CPATH_DEFAULT

    cfg = AllocCStringA(LUA_DIRSEP & Chr$(10) & LUA_PATH_SEP & Chr$(10) & _
                        LUA_PATH_MARK & Chr$(10) & LUA_EXEC_DIR & Chr$(10) & _
                        LUA_IGMARK & Chr$(10))
    lua_pushstring L, cfg
    k = AllocCStringA("config")
    lua_setfield L, -2, k
    MemFree k
    MemFree cfg

    k = AllocCStringA("loaded")
    luaL_getsubtable L, LUA_REGISTRYINDEX, CachedPtr(mLoadedTableStr, LUA_LOADED_TABLE)
    lua_setfield L, -2, k
    MemFree k

    k = AllocCStringA("preload")
    luaL_getsubtable L, LUA_REGISTRYINDEX, CachedPtr(mPreloadTableStr, LUA_PRELOAD_TABLE)
    lua_setfield L, -2, k
    MemFree k

    llFuncs(0) = AllocCStringA("require")
    llFuncs(1) = FnPtr(AddressOf ll_require)
    llFuncs(2) = 0: llFuncs(3) = 0
    lua_pushglobaltable L
    lua_pushvalue L, -2                                ' 'package' upvalue
    luaL_setfuncs L, VarPtr(llFuncs(0)), 1
    MemFree llFuncs(0)
    lua_pop L, 1                                       ' pop global table
    luaopen_package = 1
End Function
