Attribute VB_Name = "mApi2"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Role   : VB6-String convenience wrappers for mApi.bas and mAuxlib.bas
'
' Every function exposed by mApi.bas (lapi.c) and mAuxlib.bas (lauxlib.c) whose
' C signature takes a `const char *` parameter gets a `...VB` twin here that
' takes a VB6 String instead of a raw ANSI pointer.  The wrapper allocates a
' temporary C string with AllocCStringBytes, calls the original function, and
' frees the temporary.  VB6 characters are passed as their low byte (the
' port's byte-string convention used by AllocCStringBytes / BytesToVBString).
'
' The original functions are left untouched and remain the canonical
' pointer-based API.
'
' Conventions:
'   * An empty VB6 String maps to a NULL C pointer only where the C API gives
'     NULL a special meaning; the affected wrapper says so in its comment.
'   * luaL_optstringVB / luaL_optlstringVB keep the temporary default alive
'     when the argument is absent, because the C function returns that same
'     pointer to the caller.
'
' Not wrapped, and why:
'   * lua_pushfstring and luaL_error / luaL_error1 / luaL_error2 / luaL_error3
'     already take a VB6 String in the original modules; there is no pointer
'     parameter to replace.
'   * lua_typename, lua_tolstring, lua_getupvalue, lua_setupvalue and
'     luaL_typename RETURN a `const char *` but do not take one as parameter.
'   * luaL_setfuncs takes a `const luaL_Reg *` (struct array), not a
'     `const char *`.
'   * luaL_checkoption's `lst` is a `const char *const *` array, not a single
'     string; its `def` string is wrapped, `lst` stays a raw pointer.
'
' OOM: if the temporary allocation fails the wrapper raises LUA_ERRMEM through
' luaM_error, like an allocation inside the C API would.  The buffer wrappers
' (luaL_add*) obtain the lua_State from the luaL_Buffer's LB_L field.
'===============================================================================
Option Explicit

' lapi.c:374  size_t lua_stringtonumber (lua_State *L, const char *s)
Public Function lua_stringtonumberVB(ByVal L As Long, ByVal s As String) As Long
    Dim p As Long
    p = AllocCStringBytes(s)
    If p = 0 Then luaM_error L
    lua_stringtonumberVB = lua_stringtonumber(L, p)
    MemFree p
End Function

' lapi.c:530  const char *lua_pushlstring (lua_State *L, const char *s,
'                                         size_t len)
' len_ must satisfy 0 <= len_ <= Len(s): AllocCStringBytes allocates
' Len(s) + 1 bytes.
Public Function lua_pushlstringVB(ByVal L As Long, ByVal s As String, _
                                  ByVal len_ As Long) As Long
    Dim p As Long
    p = AllocCStringBytes(s)
    If p = 0 Then luaM_error L
    lua_pushlstringVB = lua_pushlstring(L, p, len_)
    MemFree p
End Function

' lapi.c:542  const char *lua_pushstring (lua_State *L, const char *s)
Public Function lua_pushstringVB(ByVal L As Long, ByVal s As String) As Long
    Dim p As Long
    p = AllocCStringBytes(s)
    If p = 0 Then luaM_error L
    lua_pushstringVB = lua_pushstring(L, p)
    MemFree p
End Function

' lapi.c:695  int lua_getglobal (lua_State *L, const char *name)
Public Function lua_getglobalVB(ByVal L As Long, ByVal name As String) As Long
    Dim p As Long
    p = AllocCStringBytes(name)
    If p = 0 Then luaM_error L
    lua_getglobalVB = lua_getglobal(L, p)
    MemFree p
End Function

' lapi.c:718  int lua_getfield (lua_State *L, int idx, const char *k)
Public Function lua_getfieldVB(ByVal L As Long, ByVal idx As Long, _
                               ByVal k As String) As Long
    Dim p As Long
    p = AllocCStringBytes(k)
    If p = 0 Then luaM_error L
    lua_getfieldVB = lua_getfield(L, idx, p)
    MemFree p
End Function

' lapi.c:876  void lua_setglobal (lua_State *L, const char *name)
Public Sub lua_setglobalVB(ByVal L As Long, ByVal name As String)
    Dim p As Long
    p = AllocCStringBytes(name)
    If p = 0 Then luaM_error L
    lua_setglobal L, p
    MemFree p
End Sub

' lapi.c:900  void lua_setfield (lua_State *L, int idx, const char *k)
Public Sub lua_setfieldVB(ByVal L As Long, ByVal idx As Long, ByVal k As String)
    Dim p As Long
    p = AllocCStringBytes(k)
    If p = 0 Then luaM_error L
    lua_setfield L, idx, p
    MemFree p
End Sub

' lapi.c:1363  void lua_warning (lua_State *L, const char *msg, int tocont)
Public Sub lua_warningVB(ByVal L As Long, ByVal msg As String, ByVal tocont As Long)
    Dim p As Long
    p = AllocCStringBytes(msg)
    If p = 0 Then luaM_error L
    lua_warning L, p, tocont
    MemFree p
End Sub

' lapi.c:1471  int lua_load (lua_State *L, lua_Reader reader, void *data,
'                           const char *chunkname, const char *mode)
' The VB6 version maps an empty chunkname or mode to NULL: a NULL chunkname
' makes lua_load use "?", and a NULL mode means "accept text and binary".
Public Function lua_loadVB(ByVal L As Long, ByVal reader As Long, _
                           ByVal data As Long, ByVal chunkname As String, _
                           ByVal mode As String) As Long
    Dim pName As Long
    Dim pMode As Long
    If Len(chunkname) > 0 Then
        pName = AllocCStringBytes(chunkname)
        If pName = 0 Then luaM_error L
    End If
    If Len(mode) > 0 Then
        pMode = AllocCStringBytes(mode)
        If pMode = 0 Then luaM_error L
    End If
    lua_loadVB = lua_load(L, reader, data, pName, pMode)
    If pName <> 0 Then MemFree pName
    If pMode <> 0 Then MemFree pMode
End Function

'===============================================================================
' mAuxlib.bas wrappers (lauxlib.c)
'===============================================================================

' lauxlib.h:  #define luaL_argcheck(L,cond,arg,extramsg)
Public Sub luaL_argcheckVB(ByVal L As Long, ByVal cond As Boolean, _
                           ByVal arg As Long, ByVal extramsg As String)
    Dim p As Long
    p = AllocCStringBytes(extramsg)
    If p = 0 Then luaM_error L
    luaL_argcheck L, cond, arg, p
    MemFree p
End Sub

' lauxlib.h:  #define luaL_argexpected(L,cond,arg,tname)
Public Sub luaL_argexpectedVB(ByVal L As Long, ByVal cond As Boolean, _
                              ByVal arg As Long, ByVal tname As String)
    Dim p As Long
    p = AllocCStringBytes(tname)
    If p = 0 Then luaM_error L
    luaL_argexpected L, cond, arg, p
    MemFree p
End Sub

' lauxlib.c:176  int luaL_argerror (lua_State *L, int arg, const char *extramsg)
Public Function luaL_argerrorVB(ByVal L As Long, ByVal arg As Long, _
                                ByVal extramsg As String) As Long
    Dim p As Long
    p = AllocCStringBytes(extramsg)
    If p = 0 Then luaM_error L
    luaL_argerrorVB = luaL_argerror(L, arg, p)
    MemFree p
End Function

' lauxlib.c:194  int luaL_typeerror (lua_State *L, int arg, const char *tname)
Public Function luaL_typeerrorVB(ByVal L As Long, ByVal arg As Long, _
                                 ByVal tname As String) As Long
    Dim p As Long
    p = AllocCStringBytes(tname)
    If p = 0 Then luaM_error L
    luaL_typeerrorVB = luaL_typeerror(L, arg, p)
    MemFree p
End Function

' lauxlib.c:246  int luaL_fileresult (lua_State *L, int stat, const char *fname)
' An empty fname maps to NULL (message without a filename).
Public Function luaL_fileresultVB(ByVal L As Long, ByVal stat As Long, _
                                  ByVal fname As String) As Long
    Dim p As Long
    If Len(fname) > 0 Then
        p = AllocCStringBytes(fname)
        If p = 0 Then luaM_error L
    End If
    luaL_fileresultVB = luaL_fileresult(L, stat, p)
    If p <> 0 Then MemFree p
End Function

' lauxlib.c:314  int luaL_newmetatable (lua_State *L, const char *tname)
Public Function luaL_newmetatableVB(ByVal L As Long, ByVal tname As String) As Long
    Dim p As Long
    p = AllocCStringBytes(tname)
    If p = 0 Then luaM_error L
    luaL_newmetatableVB = luaL_newmetatable(L, p)
    MemFree p
End Function

' lauxlib.c:327  void luaL_setmetatable (lua_State *L, const char *tname)
Public Sub luaL_setmetatableVB(ByVal L As Long, ByVal tname As String)
    Dim p As Long
    p = AllocCStringBytes(tname)
    If p = 0 Then luaM_error L
    luaL_setmetatable L, p
    MemFree p
End Sub

' lauxlib.c:333  void *luaL_testudata (lua_State *L, int ud, const char *tname)
Public Function luaL_testudataVB(ByVal L As Long, ByVal ud As Long, _
                                 ByVal tname As String) As Long
    Dim p As Long
    p = AllocCStringBytes(tname)
    If p = 0 Then luaM_error L
    luaL_testudataVB = luaL_testudata(L, ud, p)
    MemFree p
End Function

' lauxlib.c:348  void *luaL_checkudata (lua_State *L, int ud, const char *tname)
Public Function luaL_checkudataVB(ByVal L As Long, ByVal ud As Long, _
                                  ByVal tname As String) As Long
    Dim p As Long
    p = AllocCStringBytes(tname)
    If p = 0 Then luaM_error L
    luaL_checkudataVB = luaL_checkudata(L, ud, p)
    MemFree p
End Function

' lauxlib.c:363  int luaL_checkoption (lua_State *L, int arg, const char *def,
'                                    const char *const lst[])
' `lst` remains a raw pointer to the NULL-terminated array of C strings.
' An empty def maps to NULL, which makes the argument required.
Public Function luaL_checkoptionVB(ByVal L As Long, ByVal arg As Long, _
                                   ByVal def As String, ByVal lst As Long) As Long
    Dim p As Long
    If Len(def) > 0 Then
        p = AllocCStringBytes(def)
        If p = 0 Then luaM_error L
    End If
    luaL_checkoptionVB = luaL_checkoption(L, arg, p, lst)
    If p <> 0 Then MemFree p
End Function

' lauxlib.c:383  void luaL_checkstack (lua_State *L, int space, const char *msg)
' An empty msg maps to NULL ("stack overflow" without details).
Public Sub luaL_checkstackVB(ByVal L As Long, ByVal space As Long, ByVal msg As String)
    Dim p As Long
    If Len(msg) > 0 Then
        p = AllocCStringBytes(msg)
        If p = 0 Then luaM_error L
    End If
    luaL_checkstack L, space, p
    If p <> 0 Then MemFree p
End Sub

' lauxlib.c:412  const char *luaL_optlstring (lua_State *L, int arg,
'                                           const char *def, size_t *len)
' When the argument is absent the C function returns the def pointer itself,
' so the temporary default must stay alive; it is intentionally not freed on
' that path.
Public Function luaL_optlstringVB(ByVal L As Long, ByVal arg As Long, _
                                  ByVal def As String, ByVal lenPtr As Long) As Long
    Dim p As Long
    p = AllocCStringBytes(def)
    If p = 0 Then luaM_error L
    luaL_optlstringVB = luaL_optlstring(L, arg, p, lenPtr)
    If lua_isnoneornil(L, arg) = 0 Then MemFree p
End Function

' lauxlib.c:  #define luaL_optstring(L,arg,def) luaL_optlstring(L,arg,def,NULL)
' Same lifetime note as luaL_optlstringVB.
Public Function luaL_optstringVB(ByVal L As Long, ByVal arg As Long, _
                                 ByVal def As String) As Long
    Dim p As Long
    p = AllocCStringBytes(def)
    If p = 0 Then luaM_error L
    luaL_optstringVB = luaL_optstring(L, arg, p)
    If lua_isnoneornil(L, arg) = 0 Then MemFree p
End Function

' lauxlib.c:  void luaL_addlstring (luaL_Buffer *B, const char *s, size_t l)
' len_ must satisfy 0 <= len_ <= Len(s).
Public Sub luaL_addlstringVB(ByVal B As Long, ByVal s As String, ByVal len_ As Long)
    Dim p As Long
    p = AllocCStringBytes(s)
    If p = 0 Then luaM_error MemGetLong(B + LB_L)
    luaL_addlstring B, p, len_
    MemFree p
End Sub

' lauxlib.c:  void luaL_addstring (luaL_Buffer *B, const char *s)
Public Sub luaL_addstringVB(ByVal B As Long, ByVal s As String)
    Dim p As Long
    p = AllocCStringBytes(s)
    If p = 0 Then luaM_error MemGetLong(B + LB_L)
    luaL_addstring B, p
    MemFree p
End Sub

' lauxlib.c:833  int luaL_loadbufferx (lua_State *L, const char *buff,
'                                      size_t sz, const char *name,
'                                      const char *mode)
' size must satisfy 0 <= size <= Len(buff).  An empty name or mode maps to
' NULL, which makes lua_load use "?" / accept text and binary.
Public Function luaL_loadbufferxVB(ByVal L As Long, ByVal buff As String, _
                                   ByVal size As Long, ByVal name As String, _
                                   ByVal mode As String) As Long
    Dim pBuff As Long
    Dim pName As Long
    Dim pMode As Long
    pBuff = AllocCStringBytes(buff)
    If pBuff = 0 Then luaM_error L
    If Len(name) > 0 Then
        pName = AllocCStringBytes(name)
        If pName = 0 Then luaM_error L
    End If
    If Len(mode) > 0 Then
        pMode = AllocCStringBytes(mode)
        If pMode = 0 Then luaM_error L
    End If
    luaL_loadbufferxVB = luaL_loadbufferx(L, pBuff, size, pName, pMode)
    MemFree pBuff
    If pName <> 0 Then MemFree pName
    If pMode <> 0 Then MemFree pMode
End Function

' lauxlib.c:  #define luaL_loadfile(L,f) luaL_loadfilex(L,f,NULL)
Public Function luaL_loadfileVB(ByVal L As Long, ByVal f As String) As Long
    Dim p As Long
    p = AllocCStringBytes(f)
    If p = 0 Then luaM_error L
    luaL_loadfileVB = luaL_loadfile(L, p)
    MemFree p
End Function

' lauxlib.c:852  int luaL_loadstring (lua_State *L, const char *s)
Public Function luaL_loadstringVB(ByVal L As Long, ByVal s As String) As Long
    Dim p As Long
    p = AllocCStringBytes(s)
    If p = 0 Then luaM_error L
    luaL_loadstringVB = luaL_loadstring(L, p)
    MemFree p
End Function

' lauxlib.c:784  int luaL_loadfilex (lua_State *L, const char *filename,
'                                      const char *mode)
' An empty mode maps to NULL (accept text and binary).
Public Function luaL_loadfilexVB(ByVal L As Long, ByVal filename As String, _
                                 ByVal mode As String) As Long
    Dim pF As Long
    Dim pM As Long
    pF = AllocCStringBytes(filename)
    If pF = 0 Then luaM_error L
    If Len(mode) > 0 Then
        pM = AllocCStringBytes(mode)
        If pM = 0 Then luaM_error L
    End If
    luaL_loadfilexVB = luaL_loadfilex(L, pF, pM)
    MemFree pF
    If pM <> 0 Then MemFree pM
End Function

' lauxlib.c:860  int luaL_getmetafield (lua_State *L, int obj, const char *event)
Public Function luaL_getmetafieldVB(ByVal L As Long, ByVal obj As Long, _
                                    ByVal evName As String) As Long
    Dim p As Long
    p = AllocCStringBytes(evName)
    If p = 0 Then luaM_error L
    luaL_getmetafieldVB = luaL_getmetafield(L, obj, p)
    MemFree p
End Function

' lauxlib.c:876  int luaL_callmeta (lua_State *L, int obj, const char *event)
Public Function luaL_callmetaVB(ByVal L As Long, ByVal obj As Long, _
                                ByVal evName As String) As Long
    Dim p As Long
    p = AllocCStringBytes(evName)
    If p = 0 Then luaM_error L
    luaL_callmetaVB = luaL_callmeta(L, obj, p)
    MemFree p
End Function

' lauxlib.c:963  int luaL_getsubtable (lua_State *L, int idx, const char *fname)
Public Function luaL_getsubtableVB(ByVal L As Long, ByVal idx As Long, _
                                   ByVal fname As String) As Long
    Dim p As Long
    p = AllocCStringBytes(fname)
    If p = 0 Then luaM_error L
    luaL_getsubtableVB = luaL_getsubtable(L, idx, p)
    MemFree p
End Function

' lauxlib.c:983  void luaL_requiref (lua_State *L, const char *modname,
'                                    lua_CFunction openf, int glb)
Public Sub luaL_requirefVB(ByVal L As Long, ByVal modname As String, _
                           ByVal openf As Long, ByVal glb As Long)
    Dim p As Long
    p = AllocCStringBytes(modname)
    If p = 0 Then luaM_error L
    luaL_requiref L, p, openf, glb
    MemFree p
End Sub

' lauxlib.c:1003  void luaL_addgsub (luaL_Buffer *b, const char *s,
'                                     const char *p, const char *r)
Public Sub luaL_addgsubVB(ByVal bufP As Long, ByVal s As String, _
                          ByVal p As String, ByVal r As String)
    Dim ps As Long
    Dim pp As Long
    Dim pr As Long
    ps = AllocCStringBytes(s)
    If ps = 0 Then luaM_error MemGetLong(bufP + LB_L)
    pp = AllocCStringBytes(p)
    If pp = 0 Then luaM_error MemGetLong(bufP + LB_L)
    pr = AllocCStringBytes(r)
    If pr = 0 Then luaM_error MemGetLong(bufP + LB_L)
    luaL_addgsub bufP, ps, pp, pr
    MemFree ps
    MemFree pp
    MemFree pr
End Sub

' lauxlib.c:1016  const char *luaL_gsub (lua_State *L, const char *s,
'                                        const char *p, const char *r)
Public Function luaL_gsubVB(ByVal L As Long, ByVal s As String, _
                            ByVal p As String, ByVal r As String) As Long
    Dim ps As Long
    Dim pp As Long
    Dim pr As Long
    ps = AllocCStringBytes(s)
    If ps = 0 Then luaM_error L
    pp = AllocCStringBytes(p)
    If pp = 0 Then luaM_error L
    pr = AllocCStringBytes(r)
    If pr = 0 Then luaM_error L
    luaL_gsubVB = luaL_gsub(L, ps, pp, pr)
    MemFree ps
    MemFree pp
    MemFree pr
End Function

' lauxlib.c:132  void luaL_traceback (lua_State *L, lua_State *L1,
'                                     const char *msg, int level)
' An empty msg maps to NULL (no message line before "stack traceback:").
Public Sub luaL_tracebackVB(ByVal L As Long, ByVal L1 As Long, _
                            ByVal msg As String, ByVal level As Long)
    Dim p As Long
    If Len(msg) > 0 Then
        p = AllocCStringBytes(msg)
        If p = 0 Then luaM_error L
    End If
    luaL_traceback L, L1, p, level
    If p <> 0 Then MemFree p
End Sub
