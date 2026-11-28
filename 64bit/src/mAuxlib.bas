Attribute VB_Name = "mAuxlib"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\lauxlib.c (1126 lines)
' Header : lauxlib.h
' Role   : Auxiliary library: buffers, errors, check functions, references
' Status : COMPLETE (luaL_where/error locations implemented; luaL_fileresult/
'          luaL_execresult approximate Win32 errors; luaL_traceback simplified)
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'===============================================================================
Option Explicit

Private Declare Function GetLastError Lib "kernel32" () As Long

' luaL_Buffer: char *b; size_t size; size_t n; lua_State *L; union init
Private Const LB_B As Long = 0
Private Const LB_SIZE As Long = 4
Private Const LB_N As Long = 8
Private Const LB_L As Long = 12
Private Const LB_INIT As Long = 16
Private Const LUAL_BUFFERSIZE As Long = 512
Private Const LB_STRUCT As Long = LB_INIT + LUAL_BUFFERSIZE

' UBox { void *box; size_t bsize; }
Private Const UBOX_BOX As Long = 0
Private Const UBOX_SIZE As Long = 4
Private Const UBOX_STRUCT As Long = 8

Private Const LUA_NOREF As Long = -2
Private Const LUA_REFNIL As Long = -1

' lauxlib.c:43  traceback sizes
Private Const LEVELS1 As Long = 10
Private Const LEVELS2 As Long = 11

' luaL_Reg { const char *name; lua_CFunction func; }
Private Const REG_NAME As Long = 0
Private Const REG_FUNC As Long = 4
Private Const REG_SIZE As Long = 8

' cached empty string for luaL_where
Private mEmptyCache As Long

'--- small helpers --------------------------------------------------------------

' #define luaL_getmetatable(L,n) lua_getfield(L, LUA_REGISTRYINDEX, (n))
Private Function luaL_getmetatable(ByVal L As Long, ByVal n As Long) As Long
    luaL_getmetatable = lua_getfield(L, LUA_REGISTRYINDEX, n)
End Function

' #define luaL_typename(L,i) lua_typename(L, lua_type(L,(i)))
Public Function luaL_typename(ByVal L As Long, ByVal idx As Long) As Long
    luaL_typename = lua_typename(L, lua_type(L, idx))
End Function

' #define luaL_argcheck(L,cond,arg,extramsg)
Public Sub luaL_argcheck(ByVal L As Long, ByVal cond As Boolean, ByVal arg As Long, _
                         ByVal extramsg As Long)
    If Not cond Then luaL_argerror L, arg, extramsg
End Sub

' #define luaL_argexpected(L,cond,arg,tname)
Public Sub luaL_argexpected(ByVal L As Long, ByVal cond As Boolean, ByVal arg As Long, _
                            ByVal tname As Long)
    If Not cond Then luaL_typeerror L, arg, tname
End Sub

'--- errors ---------------------------------------------------------------------

' lauxlib.c:176  int luaL_argerror (lua_State *L, int arg, const char *extramsg)
Public Function luaL_argerror(ByVal L As Long, ByVal arg As Long, _
                              ByVal extramsg As Long) As Long
    Dim ar As Long
    Dim namePtr As Long
    Dim nameWhatP As Long
    Dim name As String

    ar = MemAllocZero(DB_SIZE)
    If lua_getstack(L, 0, ar) = 0 Then             ' no stack frame?
        MemFree ar
        luaL_argerror = luaL_error2(L, "bad argument #%d (%s)", arg, CStringA(extramsg))
        Exit Function
    End If
    Call lua_getinfo(L, "n", ar)
    nameWhatP = MemGetLong(ar + DB_NAMEWHAT)
    If nameWhatP <> 0 Then
        If CStringA(nameWhatP) = "method" Then
            arg = arg - 1                          ' do not count 'self'
            If arg = 0 Then                        ' error is in self itself?
                namePtr = MemGetLong(ar + DB_NAME)
                If namePtr <> 0 Then name = CStringA(namePtr)
                MemFree ar
                luaL_argerror = luaL_error2(L, "calling '%s' on bad self (%s)", _
                                            name, CStringA(extramsg))
                Exit Function
            End If
        End If
    End If
    namePtr = MemGetLong(ar + DB_NAME)
    If namePtr = 0 Then
        If tbPushglobalfuncname(L, ar) Then        ' try a global name
            name = CStringA(lua_tostring(L, -1))
        Else
            name = "?"
        End If
    Else
        name = CStringA(namePtr)
    End If
    MemFree ar
    luaL_argerror = luaL_error3(L, "bad argument #%d to '%s' (%s)", _
                                arg, name, CStringA(extramsg))
End Function

' lauxlib.c:194  int luaL_typeerror (lua_State *L, int arg, const char *tname)
Public Function luaL_typeerror(ByVal L As Long, ByVal arg As Long, _
                               ByVal tname As Long) As Long
    Dim tt As Long
    Dim typearg As String
    Dim nmP As Long
    Dim msg As Long

    nmP = AllocCStringA("__name")
    tt = luaL_getmetafield(L, arg, nmP)
    MemFree nmP
    If tt = LUA_TSTRING Then
        typearg = CStringA(lua_tostring(L, -1))    ' use the given type name
    ElseIf lua_type(L, arg) = LUA_TLIGHTUSERDATA Then
        typearg = "light userdata"                 ' special name for messages
    Else
        typearg = CStringA(luaL_typename(L, arg))  ' standard name
    End If
    msg = luaO_pushfstring2(L, "%s expected, got %s", CStringA(tname), typearg)
    luaL_typeerror = luaL_argerror(L, arg, msg)
End Function

' lauxlib.c:208  static void tag_error (lua_State *L, int arg, int tag)
Private Sub tag_error(ByVal L As Long, ByVal arg As Long, ByVal tag As Long)
    luaL_typeerror L, arg, lua_typename(L, tag)
End Sub

' lauxlib.c:217  void luaL_where (lua_State *L, int level)
Public Sub luaL_where(ByVal L As Long, ByVal level As Long)
    Dim ar As Long

    ar = MemAllocZero(DB_SIZE)
    If lua_getstack(L, level, ar) <> 0 Then        ' check function at level
        Call lua_getinfo(L, "Sl", ar)              ' get info about it
        If MemGetLong(ar + DB_CURRENTLINE) > 0 Then   ' is there info?
            Call luaO_pushfstring2(L, "%s:%d: ", _
                 CStringA(ar + DB_SHORT_SRC), _
                 MemGetLong(ar + DB_CURRENTLINE))
            MemFree ar
            Exit Sub
        End If
    End If
    lua_pushstring L, mEmptyPtr()                  ' no information available
    MemFree ar
End Sub

Private Function mEmptyPtr() As Long
    If mEmptyCache = 0 Then mEmptyCache = AllocCStringA("")
    mEmptyPtr = mEmptyCache
End Function

' lauxlib.c:235  int luaL_error (lua_State *L, const char *fmt, ...)
Public Function luaL_error(ByVal L As Long, ByVal fmt As String) As Long
    luaL_where L, 1
    luaO_pushfstring L, fmt
    lua_concat L, 2
    luaL_error = lua_error(L)
End Function

Public Function luaL_error1(ByVal L As Long, ByVal fmt As String, ByVal a1 As Variant) As Long
    luaL_where L, 1
    luaO_pushfstring1 L, fmt, a1
    lua_concat L, 2
    luaL_error1 = lua_error(L)
End Function

Public Function luaL_error2(ByVal L As Long, ByVal fmt As String, ByVal a1 As Variant, _
                            ByVal a2 As Variant) As Long
    luaL_where L, 1
    luaO_pushfstring2 L, fmt, a1, a2
    lua_concat L, 2
    luaL_error2 = lua_error(L)
End Function

Public Function luaL_error3(ByVal L As Long, ByVal fmt As String, ByVal a1 As Variant, _
                            ByVal a2 As Variant, ByVal a3 As Variant) As Long
    luaL_where L, 1
    luaO_pushfstring3 L, fmt, a1, a2, a3
    lua_concat L, 2
    luaL_error3 = lua_error(L)
End Function

' lauxlib.c:246  int luaL_fileresult (lua_State *L, int stat, const char *fname)
Public Function luaL_fileresult(ByVal L As Long, ByVal stat As Long, _
                                ByVal fname As Long) As Long
    Dim en As Long
    Dim msg As Long
    If stat <> 0 Then
        lua_pushboolean L, 1
        luaL_fileresult = 1
    Else
        en = GetLastError()
        msg = crt_strerror(en)
        lua_pushnil L
        If fname <> 0 Then
            luaO_pushfstring2 L, "%s: %s", CStringA(fname), CStringA(msg)
        Else
            luaO_pushfstring1 L, "%s", CStringA(msg)
        End If
        lua_pushinteger L, en
        luaL_fileresult = 3
    End If
End Function

' lauxlib.c:288  int luaL_execresult (lua_State *L, int stat)
Public Function luaL_execresult(ByVal L As Long, ByVal stat As Long) As Long
    If stat = 0 Then
        lua_pushboolean L, 1
        lua_pushstring L, AllocCStringA("exit")
        lua_pushinteger L, 0
    Else
        lua_pushnil L
        lua_pushstring L, AllocCStringA("exit")
        lua_pushinteger L, stat
    End If
    luaL_execresult = 3
End Function

'--- metatables / userdata ------------------------------------------------------

' lauxlib.c:314  int luaL_newmetatable (lua_State *L, const char *tname)
Public Function luaL_newmetatable(ByVal L As Long, ByVal tname As Long) As Long
    If luaL_getmetatable(L, tname) <> LUA_TNIL Then
        luaL_newmetatable = 0
        Exit Function
    End If
    lua_pop L, 1
    lua_createtable L, 0, 2
    lua_pushstring L, tname
    lua_setfield L, -2, AllocCStringA("__name")
    lua_pushvalue L, -1
    lua_setfield L, LUA_REGISTRYINDEX, tname
    luaL_newmetatable = 1
End Function

' lauxlib.c:327  void luaL_setmetatable (lua_State *L, const char *tname)
Public Sub luaL_setmetatable(ByVal L As Long, ByVal tname As Long)
    luaL_getmetatable L, tname
    lua_setmetatable L, -2
End Sub

' lauxlib.c:333  void *luaL_testudata (lua_State *L, int ud, const char *tname)
Public Function luaL_testudata(ByVal L As Long, ByVal ud As Long, ByVal tname As Long) As Long
    Dim p As Long
    p = lua_touserdata(L, ud)
    luaL_testudata = 0
    If p = 0 Then Exit Function
    If lua_getmetatable(L, ud) = 0 Then Exit Function
    luaL_getmetatable L, tname
    If lua_rawequal(L, -1, -2) = 0 Then p = 0
    lua_pop L, 2
    luaL_testudata = p
End Function

' lauxlib.c:348  void *luaL_checkudata (lua_State *L, int ud, const char *tname)
Public Function luaL_checkudata(ByVal L As Long, ByVal ud As Long, ByVal tname As Long) As Long
    Dim p As Long
    p = luaL_testudata(L, ud, tname)
    luaL_argexpected L, (p <> 0), ud, tname
    luaL_checkudata = p
End Function

'--- argument check functions ---------------------------------------------------

' lauxlib.c:363  int luaL_checkoption (lua_State *L, int arg, const char *def,
'                                      const char *const lst[])
Public Function luaL_checkoption(ByVal L As Long, ByVal arg As Long, ByVal def As Long, _
                                 ByVal lst As Long) As Long
    Dim name As Long
    Dim nameS As String
    Dim i As Long
    Dim p As Long
    If def <> 0 Then
        name = luaL_optstring(L, arg, def)
    Else
        name = luaL_checkstring(L, arg)
    End If
    nameS = CStringA(name)
    i = 0
    Do
        p = MemGetLong(lst + i * 4)
        If p = 0 Then Exit Do
        If CStringA(p) = nameS Then
            luaL_checkoption = i
            Exit Function
        End If
        i = i + 1
    Loop
    luaL_checkoption = luaL_argerror(L, arg, _
        AllocCStringA("invalid option '" & nameS & "'"))
End Function

' lauxlib.c:383  void luaL_checkstack (lua_State *L, int space, const char *msg)
Public Sub luaL_checkstack(ByVal L As Long, ByVal space As Long, ByVal msg As Long)
    If lua_checkstack(L, space) = 0 Then
        If msg <> 0 Then
            luaL_error1 L, "stack overflow (%s)", CStringA(msg)
        Else
            luaL_error L, "stack overflow"
        End If
    End If
End Sub

' lauxlib.c:393  void luaL_checktype (lua_State *L, int arg, int t)
Public Sub luaL_checktype(ByVal L As Long, ByVal arg As Long, ByVal t As Long)
    If lua_type(L, arg) <> t Then tag_error L, arg, t
End Sub

' lauxlib.c:399  void luaL_checkany (lua_State *L, int arg)
Public Sub luaL_checkany(ByVal L As Long, ByVal arg As Long)
    If lua_type(L, arg) = LUA_TNONE Then
        luaL_argerror L, arg, AllocCStringA("value expected")
    End If
End Sub

' lauxlib.c:405  const char *luaL_checklstring (lua_State *L, int arg, size_t *len)
Public Function luaL_checklstring(ByVal L As Long, ByVal arg As Long, _
                                  ByVal lenPtr As Long) As Long
    Dim s As Long
    s = lua_tolstring(L, arg, lenPtr)
    If s = 0 Then tag_error L, arg, LUA_TSTRING
    luaL_checklstring = s
End Function

' lauxlib.c:412  const char *luaL_optlstring (lua_State *L, int arg, const char *def,
'                                          size_t *len)
Public Function luaL_optlstring(ByVal L As Long, ByVal arg As Long, ByVal def As Long, _
                                ByVal lenPtr As Long) As Long
    If lua_isnoneornil(L, arg) <> 0 Then
        If lenPtr <> 0 Then
            If def = 0 Then
                MemPutLong lenPtr, 0
            Else
                MemPutLong lenPtr, crt_strlen(def)
            End If
        End If
        luaL_optlstring = def
    Else
        luaL_optlstring = luaL_checklstring(L, arg, lenPtr)
    End If
End Function

Public Function luaL_checkstring(ByVal L As Long, ByVal arg As Long) As Long
    luaL_checkstring = luaL_checklstring(L, arg, 0)
End Function

Public Function luaL_optstring(ByVal L As Long, ByVal arg As Long, ByVal def As Long) As Long
    luaL_optstring = luaL_optlstring(L, arg, def, 0)
End Function

' lauxlib.c:423  lua_Number luaL_checknumber (lua_State *L, int arg)
Public Function luaL_checknumber(ByVal L As Long, ByVal arg As Long) As Double
    Dim isnum As Long
    Dim d As Double
    isnum = 0
    d = lua_tonumberx(L, arg, VarPtr(isnum))
    If isnum = 0 Then tag_error L, arg, LUA_TNUMBER
    luaL_checknumber = d
End Function

' lauxlib.c:432  lua_Number luaL_optnumber (lua_State *L, int arg, lua_Number def)
Public Function luaL_optnumber(ByVal L As Long, ByVal arg As Long, ByVal def As Double) As Double
    If lua_isnoneornil(L, arg) <> 0 Then
        luaL_optnumber = def
    Else
        luaL_optnumber = luaL_checknumber(L, arg)
    End If
End Function

' lauxlib.c:437  static void interror (lua_State *L, int arg)
Private Sub interror(ByVal L As Long, ByVal arg As Long)
    If lua_isnumber(L, arg) <> 0 Then
        luaL_argerror L, arg, AllocCStringA("number has no integer representation")
    Else
        tag_error L, arg, LUA_TNUMBER
    End If
End Sub

' lauxlib.c:445  lua_Integer luaL_checkinteger (lua_State *L, int arg)
' 32-bit compatibility view: values outside the signed 32-bit range raise an
' error instead of being truncated.
Public Function luaL_checkinteger(ByVal L As Long, ByVal arg As Long) As Long
    Dim v As Currency
    v = luaL_checkinteger64(L, arg)
    If Not I64InLongRange(v) Then luaL_error L, "integer does not fit in 32 bits"
    luaL_checkinteger = I64Lo(v)
End Function

' lauxlib.c:455  lua_Integer luaL_optinteger (lua_State *L, int arg, lua_Integer def)
Public Function luaL_optinteger(ByVal L As Long, ByVal arg As Long, ByVal def As Long) As Long
    If lua_isnoneornil(L, arg) <> 0 Then
        luaL_optinteger = def
    Else
        luaL_optinteger = luaL_checkinteger(L, arg)
    End If
End Function

Public Function luaL_checkinteger64(ByVal L As Long, ByVal arg As Long) As Currency
    Dim isnum As Long
    Dim v As Currency
    isnum = 0
    v = lua_tointegerx64(L, arg, VarPtr(isnum))
    If isnum = 0 Then interror L, arg
    luaL_checkinteger64 = v
End Function

Public Function luaL_optinteger64(ByVal L As Long, ByVal arg As Long, ByVal def As Currency) As Currency
    If lua_isnoneornil(L, arg) <> 0 Then
        luaL_optinteger64 = def
    Else
        luaL_optinteger64 = luaL_checkinteger64(L, arg)
    End If
End Function

'--- generic buffer -------------------------------------------------------------

' lauxlib.c:535  static size_t newbuffsize (luaL_Buffer *B, size_t sz)
Private Function newbuffsize(ByVal B As Long, ByVal sz As Long) As Long
    Dim newsize As Long
    Dim n As Long
    newsize = U32Div(MulW32(MemGetLong(B + LB_SIZE), 3), 2)
    n = MemGetLong(B + LB_N)
    If U32Less(MAX_SIZET - sz, n) Then
        luaL_error MemGetLong(B + LB_L), "buffer too large"
    End If
    If U32Less(newsize, n + sz) Then newsize = n + sz
    newbuffsize = newsize
End Function

' lauxlib.c:550  static char *prepbuffsize (luaL_Buffer *B, size_t sz, int boxidx)
Private Function prepbuffsize(ByVal B As Long, ByVal sz As Long, ByVal boxidx As Long) As Long
    Dim pL As Long
    Dim pNew As Long
    Dim pSize As Long
    Dim pB As Long
    Dim pN As Long

    If MemGetLong(B + LB_SIZE) - MemGetLong(B + LB_N) >= sz Then
        prepbuffsize = MemGetLong(B + LB_B) + MemGetLong(B + LB_N)
        Exit Function
    End If
    pL = MemGetLong(B + LB_L)
    pB = MemGetLong(B + LB_B)
    pN = MemGetLong(B + LB_N)
    pSize = newbuffsize(B, sz)
    If pB = B + LB_INIT Then
        pNew = MemAlloc(pSize)
        If pN > 0 Then MemCopy pNew, pB, pN
    Else
        pNew = MemRealloc(pB, pSize)
    End If
    If pNew = 0 And pSize > 0 Then
        luaL_error pL, "not enough memory"
    End If
    MemPutLong B + LB_B, pNew
    MemPutLong B + LB_SIZE, pSize
    prepbuffsize = pNew + pN
End Function

' lauxlib.c:578  char *luaL_prepbuffsize (luaL_Buffer *B, size_t sz)
Public Function luaL_prepbuffsize(ByVal B As Long, ByVal sz As Long) As Long
    luaL_prepbuffsize = prepbuffsize(B, sz, -1)
End Function

' lauxlib.c:583  void luaL_addlstring (luaL_Buffer *B, const char *s, size_t l)
Public Sub luaL_addlstring(ByVal B As Long, ByVal strP As Long, ByVal lenP As Long)
    Dim destB As Long
    If lenP > 0 Then
        destB = prepbuffsize(B, lenP, -1)
        MemCopy destB, strP, lenP
        MemPutLong B + LB_N, MemGetLong(B + LB_N) + lenP
    End If
End Sub

' lauxlib.c:592  void luaL_addstring (luaL_Buffer *B, const char *s)
Public Sub luaL_addstring(ByVal B As Long, ByVal strP As Long)
    luaL_addlstring B, strP, crt_strlen(strP)
End Sub

' lauxlib.c:597  void luaL_pushresult (luaL_Buffer *B)
Public Sub luaL_pushresult(ByVal B As Long)
    Dim L As Long
    Dim bufPtr As Long
    L = MemGetLong(B + LB_L)
    bufPtr = MemGetLong(B + LB_B)
    lua_pushlstring L, bufPtr, MemGetLong(B + LB_N)
    If bufPtr <> B + LB_INIT Then MemFree bufPtr
    MemPutLong B + LB_B, B + LB_INIT
    MemPutLong B + LB_SIZE, LUAL_BUFFERSIZE
    MemPutLong B + LB_N, 0
    lua_remove L, -2
End Sub

' lauxlib.c:607  void luaL_pushresultsize (luaL_Buffer *B, size_t sz)
Public Sub luaL_pushresultsize(ByVal B As Long, ByVal sz As Long)
    MemPutLong B + LB_N, MemGetLong(B + LB_N) + sz
    luaL_pushresult B
End Sub

' lauxlib.c:622  void luaL_addvalue (luaL_Buffer *B)
Public Sub luaL_addvalue(ByVal B As Long)
    Dim L As Long
    Dim ln As Long
    Dim strP As Long
    Dim dstB As Long
    L = MemGetLong(B + LB_L)
    ln = 0
    strP = lua_tolstring(L, -1, VarPtr(ln))
    dstB = prepbuffsize(B, ln, -2)
    MemCopy dstB, strP, ln
    MemPutLong B + LB_N, MemGetLong(B + LB_N) + ln
    lua_pop L, 1
End Sub

' lauxlib.c:633  void luaL_buffinit (lua_State *L, luaL_Buffer *B)
Public Sub luaL_buffinit(ByVal L As Long, ByVal B As Long)
    MemPutLong B + LB_L, L
    MemPutLong B + LB_B, B + LB_INIT
    MemPutLong B + LB_N, 0
    MemPutLong B + LB_SIZE, LUAL_BUFFERSIZE
    lua_pushlightuserdata L, B
End Sub

' lauxlib.c:642  char *luaL_buffinitsize (lua_State *L, luaL_Buffer *B, size_t sz)
Public Function luaL_buffinitsize(ByVal L As Long, ByVal B As Long, ByVal sz As Long) As Long
    luaL_buffinit L, B
    luaL_buffinitsize = prepbuffsize(B, sz, -1)
End Function

' lauxlib.c:200  #define luaL_addsize(B,s) ((B)->n += (s))
Public Sub luaL_addsize(ByVal B As Long, ByVal s As Long)
    MemPutLong B + LB_N, MemGetLong(B + LB_N) + s
End Sub

' lauxlib.c:196  #define luaL_addchar(B,c)
Public Sub luaL_addchar(ByVal B As Long, ByVal c As Long)
    If MemGetLong(B + LB_N) >= MemGetLong(B + LB_SIZE) Then
        prepbuffsize B, 1, -1
    End If
    MemPutByte MemGetLong(B + LB_B) + MemGetLong(B + LB_N), c And &HFF
    MemPutLong B + LB_N, MemGetLong(B + LB_N) + 1
End Sub

' #define luaL_bufflen(bf) ((bf)->n)
Public Function luaL_bufflen(ByVal B As Long) As Long
    luaL_bufflen = MemGetLong(B + LB_N)
End Function

' #define luaL_buffaddr(bf) ((bf)->b)
Public Function luaL_buffaddr(ByVal B As Long) As Long
    luaL_buffaddr = MemGetLong(B + LB_B)
End Function

' #define luaL_prepbuffer(B) luaL_prepbuffsize(B, LUAL_BUFFERSIZE)
Public Function luaL_prepbuffer(ByVal B As Long) As Long
    luaL_prepbuffer = luaL_prepbuffsize(B, LUAL_BUFFERSIZE)
End Function

'--- reference system -----------------------------------------------------------

Private Function freelistIndex() As Long
    freelistIndex = LUA_RIDX_LAST + 1
End Function

' lauxlib.c:664  int luaL_ref (lua_State *L, int t)
Public Function luaL_ref(ByVal L As Long, ByVal t As Long) As Long
    Dim ref As Long
    If lua_isnil(L, -1) <> 0 Then
        lua_pop L, 1
        luaL_ref = LUA_REFNIL
        Exit Function
    End If
    t = lua_absindex(L, t)
    If lua_rawgeti(L, t, freelistIndex()) = LUA_TNIL Then
        ref = 0
        lua_pushinteger L, 0
        lua_rawseti L, t, freelistIndex()
    Else
        ref = lua_tointegerx(L, -1, 0)
    End If
    lua_pop L, 1
    If ref <> 0 Then
        lua_rawgeti L, t, ref
        lua_rawseti L, t, freelistIndex()
    Else
        ref = lua_rawlen(L, t) + 1
    End If
    lua_rawseti L, t, ref
    luaL_ref = ref
End Function

' lauxlib.c:692  void luaL_unref (lua_State *L, int t, int ref)
Public Sub luaL_unref(ByVal L As Long, ByVal t As Long, ByVal ref As Long)
    If ref >= 0 Then
        t = lua_absindex(L, t)
        lua_rawgeti L, t, freelistIndex()
        lua_rawseti L, t, ref
        lua_pushinteger L, ref
        lua_rawseti L, t, freelistIndex()
    End If
End Sub

'--- load functions -------------------------------------------------------------

' lauxlib.c:833  static const char *getS (lua_State *L, void *ud, size_t *size)
Private Function getS(ByVal L As Long, ByVal ud As Long, ByVal sizePtr As Long) As Long
    If MemGetLong(ud + 4) = 0 Then
        MemPutLong sizePtr, 0
        getS = 0
        Exit Function
    End If
    getS = MemGetLong(ud)
    MemPutLong sizePtr, MemGetLong(ud + 4)
    MemPutLong ud + 4, 0
End Function

' lauxlib.c:843  int luaL_loadbufferx (lua_State *L, const char *buff, size_t size,
'                                        const char *name, const char *mode)
Public Function luaL_loadbufferx(ByVal L As Long, ByVal buff As Long, ByVal size As Long, _
                                 ByVal nm As Long, ByVal mode As Long) As Long
    Dim ud As Long
    ud = MemAllocZero(8)
    MemPutLong ud, buff
    MemPutLong ud + 4, size
    luaL_loadbufferx = lua_load(L, FnPtr(AddressOf getS), ud, nm, mode)
    MemFree ud
End Function

' #define luaL_loadfile(L,f) luaL_loadfilex(L,f,NULL)
Public Function luaL_loadfile(ByVal L As Long, ByVal f As Long) As Long
    luaL_loadfile = luaL_loadfilex(L, f, 0)
End Function

' lauxlib.c:852  int luaL_loadstring (lua_State *L, const char *s)
Public Function luaL_loadstring(ByVal L As Long, ByVal s As Long) As Long
    luaL_loadstring = luaL_loadbufferx(L, s, crt_strlen(s), s, 0)
End Function

' lauxlib.c:784  int luaL_loadfilex (lua_State *L, const char *filename,
'                                      const char *mode)
Public Function luaL_loadfilex(ByVal L As Long, ByVal filename As Long, _
                               ByVal mode As Long) As Long
    Dim f As Long
    Dim m As Long
    Dim p As Long
    Dim sz As Long
    Dim got As Long
    Dim status As Long
    Dim nm As String
    Dim skip As Long
    Dim nmPtr As Long

    If filename = 0 Then
        lua_pushstring L, AllocCStringA("cannot read stdin")
        luaL_loadfilex = LUA_ERRFILE
        Exit Function
    End If
    m = AllocCStringA("rb")
    f = crt_fopen(filename, m)
    MemFree m
    If f = 0 Then
        luaL_fileresult L, 0, filename
        luaL_loadfilex = LUA_ERRFILE
        Exit Function
    End If
    crt_fseek f, 0, 2
    sz = crt_ftell(f)
    crt_fseek f, 0, 0
    p = MemAlloc(sz + 1)
    got = crt_fread(p, 1, sz, f)
    crt_fclose f

    skip = 0
    If got >= 3 Then
        If MemGetByte(p) = &HEF And MemGetByte(p + 1) = &HBB And _
           MemGetByte(p + 2) = &HBF Then skip = 3
    End If
    If skip < got Then
        If MemGetByte(p + skip) = Asc("#") Then
            Do While skip < got
                If MemGetByte(p + skip) = 10 Then
                    skip = skip + 1
                    Exit Do
                End If
                skip = skip + 1
            Loop
        End If
    End If

    nm = "@" & CStringA(filename)
    nmPtr = AllocCStringA(nm)
    status = luaL_loadbufferx(L, p + skip, got - skip, nmPtr, mode)
    MemFree nmPtr
    MemFree p
    luaL_loadfilex = status
End Function

'--- metafields / conversion ----------------------------------------------------

' lauxlib.c:860  int luaL_getmetafield (lua_State *L, int obj, const char *event)
Public Function luaL_getmetafield(ByVal L As Long, ByVal obj As Long, _
                                  ByVal evName As Long) As Long
    Dim tt As Long
    If lua_getmetatable(L, obj) = 0 Then
        luaL_getmetafield = LUA_TNIL
        Exit Function
    End If
    lua_pushstring L, evName
    tt = lua_rawget(L, -2)
    If tt = LUA_TNIL Then
        lua_pop L, 2
    Else
        lua_remove L, -2
    End If
    luaL_getmetafield = tt
End Function

' lauxlib.c:876  int luaL_callmeta (lua_State *L, int obj, const char *event)
Public Function luaL_callmeta(ByVal L As Long, ByVal obj As Long, ByVal evName As Long) As Long
    Dim ai As Long
    ai = lua_absindex(L, obj)
    If luaL_getmetafield(L, ai, evName) = LUA_TNIL Then
        luaL_callmeta = 0
        Exit Function
    End If
    lua_pushvalue L, ai
    lua_call L, 1, 1
    luaL_callmeta = 1
End Function

' lauxlib.c:886  lua_Integer luaL_len (lua_State *L, int idx)
Public Function luaL_len(ByVal L As Long, ByVal idx As Long) As Long
    Dim v As Currency
    v = luaL_len64(L, idx)
    If Not I64InLongRange(v) Then luaL_error L, "object length does not fit in 32 bits"
    luaL_len = I64Lo(v)
End Function

Public Function luaL_len64(ByVal L As Long, ByVal idx As Long) As Currency
    Dim isnum As Long
    lua_len L, idx
    isnum = 0
    luaL_len64 = lua_tointegerx64(L, -1, VarPtr(isnum))
    If isnum = 0 Then luaL_error L, "object length is not an integer"
    lua_pop L, 1
End Function

' lauxlib.c:898  const char *luaL_tolstring (lua_State *L, int idx, size_t *len)
Public Function luaL_tolstring(ByVal L As Long, ByVal idx As Long, ByVal lenPtr As Long) As Long
    Dim kind As String
    Dim tt As Long
    idx = lua_absindex(L, idx)
    If luaL_callmeta(L, idx, AllocCStringA("__tostring")) <> 0 Then
        If lua_isstring(L, -1) = 0 Then
            luaL_error L, "'__tostring' must return a string"
        End If
    Else
        Select Case lua_type(L, idx)
            Case LUA_TNUMBER
                lua_pushvalue L, idx
                luaO_tostring L, s2v(MemGetLong(L + LS_TOP) - SV_SIZE)
            Case LUA_TSTRING
                lua_pushvalue L, idx
            Case LUA_TBOOLEAN
                If lua_toboolean(L, idx) <> 0 Then
                    lua_pushstring L, AllocCStringA("true")
                Else
                    lua_pushstring L, AllocCStringA("false")
                End If
            Case LUA_TNIL
                lua_pushstring L, AllocCStringA("nil")
            Case Else
                tt = luaL_getmetafield(L, idx, AllocCStringA("__name"))
                If tt = LUA_TSTRING Then
                    kind = CStringA(lua_tostring(L, -1))
                Else
                    kind = CStringA(luaL_typename(L, idx))
                End If
                luaO_pushfstring2 L, "%s: %p", kind, lua_topointer(L, idx)
                If tt <> LUA_TNIL Then lua_remove L, -2
        End Select
    End If
    luaL_tolstring = lua_tolstring(L, -1, lenPtr)
End Function

'--- registration / require -----------------------------------------------------

' lauxlib.c:942  void luaL_setfuncs (lua_State *L, const luaL_Reg *l, int nup)
Public Sub luaL_setfuncs(ByVal L As Long, ByVal regArr As Long, ByVal nup As Long)
    Dim p As Long
    Dim nameP As Long
    Dim funcP As Long
    Dim i As Long
    luaL_checkstack L, nup, AllocCStringA("too many upvalues")
    p = regArr
    Do
        nameP = MemGetLong(p + REG_NAME)
        If nameP = 0 Then Exit Do
        funcP = MemGetLong(p + REG_FUNC)
        If funcP = 0 Then
            lua_pushboolean L, 0
        Else
            For i = 0 To nup - 1
                lua_pushvalue L, -nup
            Next i
            lua_pushcclosure L, funcP, nup
        End If
        lua_setfield L, -(nup + 2), nameP
        p = p + REG_SIZE
    Loop
    lua_pop L, nup
End Sub

' lauxlib.c:963  int luaL_getsubtable (lua_State *L, int idx, const char *fname)
Public Function luaL_getsubtable(ByVal L As Long, ByVal idx As Long, _
                                 ByVal fname As Long) As Long
    If lua_getfield(L, idx, fname) = LUA_TTABLE Then
        luaL_getsubtable = 1
    Else
        lua_pop L, 1
        idx = lua_absindex(L, idx)
        lua_newtable L
        lua_pushvalue L, -1
        lua_setfield L, idx, fname
        luaL_getsubtable = 0
    End If
End Function

' lauxlib.c:983  void luaL_requiref (lua_State *L, const char *modname,
'                                     lua_CFunction openf, int glb)
Public Sub luaL_requiref(ByVal L As Long, ByVal modname As Long, ByVal openf As Long, _
                         ByVal glb As Long)
    Dim loaded As Long
    loaded = AllocCStringA("_LOADED")
    luaL_getsubtable L, LUA_REGISTRYINDEX, loaded
    MemFree loaded
    lua_getfield L, -1, modname
    If lua_toboolean(L, -1) = 0 Then
        lua_pop L, 1
        lua_pushcfunction L, openf
        lua_pushstring L, modname
        lua_call L, 1, 1
        lua_pushvalue L, -1
        lua_setfield L, -3, modname
    End If
    lua_remove L, -2
    If glb <> 0 Then
        lua_pushvalue L, -1
        lua_setglobal L, modname
    End If
End Sub

' lauxlib.c:1003  void luaL_addgsub (luaL_Buffer *b, const char *s,
'                                      const char *p, const char *r)
Public Sub luaL_addgsub(ByVal bufP As Long, ByVal srcP As Long, ByVal patP As Long, _
                        ByVal repP As Long)
    Dim ss As String
    Dim pp As String
    Dim pos As Long
    Dim ln As Long
    ss = CStringA(srcP)
    pp = CStringA(patP)
    ln = Len(pp)
    pos = InStr(1, ss, pp, vbBinaryCompare)
    Do While pos > 0
        If pos > 1 Then luaL_addstring bufP, AllocCStringA(Left$(ss, pos - 1))
        luaL_addstring bufP, repP
        ss = Mid$(ss, pos + ln)
        pos = InStr(1, ss, pp, vbBinaryCompare)
    Loop
    luaL_addstring bufP, AllocCStringA(ss)
End Sub

' lauxlib.c:1016  const char *luaL_gsub (lua_State *L, const char *s,
'                                        const char *p, const char *r)
Public Function luaL_gsub(ByVal L As Long, ByVal srcP As Long, ByVal patP As Long, _
                          ByVal repP As Long) As Long
    Dim B As Long
    B = MemAllocZero(LB_STRUCT)
    luaL_buffinit L, B
    luaL_addgsub B, srcP, patP, repP
    luaL_pushresult B
    MemFree B
    luaL_gsub = lua_tostring(L, -1)
End Function

'--- state creation -------------------------------------------------------------

' lauxlib.c:1026  static void *l_alloc (void *ud, void *ptr, size_t osize,
'                                       size_t nsize)
Private Function l_alloc(ByVal ud As Long, ByVal ptr As Long, ByVal osize As Long, _
                         ByVal nsize As Long) As Long
    If nsize = 0 Then
        If ptr <> 0 Then MemFree ptr
        l_alloc = 0
    ElseIf ptr = 0 Then
        l_alloc = MemAlloc(nsize)
    Else
        l_alloc = MemRealloc(ptr, nsize)
    End If
End Function

' lauxlib.c:1108  lua_State *luaL_newstate (void)
Public Function luaL_newstate() As Long
    luaL_newstate = lua_newstate(FnPtr(AddressOf l_alloc), 0)
End Function

' lauxlib.c:1118  void luaL_checkversion_ (lua_State *L, lua_Number ver,
'                                         size_t sz)
Public Sub luaL_checkversion_(ByVal L As Long, ByVal ver As Double, ByVal sz As Long)
    If ver <> CDbl(LUA_VERSION_NUM) Then
        luaL_error2 L, "version mismatch: app. needs %f, Lua core provides %f", _
                    ver, CDbl(LUA_VERSION_NUM)
    End If
End Sub

'===============================================================================
' Traceback (lauxlib.c:43..165)
'===============================================================================

' lauxlib.c:52  static int findfield (lua_State *L, int objidx, int level)
Private Function tbFindfield(ByVal L As Long, ByVal objidx As Long, _
                             ByVal level As Long) As Boolean
    Dim dotP As Long

    If level = 0 Then Exit Function
    If lua_istable(L, -1) = 0 Then Exit Function
    lua_pushnil L
    Do While lua_next(L, -2) <> 0
        If lua_type(L, -2) = LUA_TSTRING Then
            If lua_rawequal(L, objidx, -1) <> 0 Then
                lua_pop L, 1                       ' remove value, keep name
                tbFindfield = True
                Exit Function
            ElseIf tbFindfield(L, objidx, level - 1) Then
                dotP = AllocCStringA(".")
                lua_pushstring L, dotP             ' '.' between the names
                MemFree dotP
                lua_replace L, -3
                lua_concat L, 3                    ' lib_name.field_name
                tbFindfield = True
                Exit Function
            End If
        End If
        lua_pop L, 1                               ' remove value
    Loop
    tbFindfield = False
End Function

' lauxlib.c:79  static int pushglobalfuncname (lua_State *L, lua_Debug *ar)
Private Function tbPushglobalfuncname(ByVal L As Long, ByVal ar As Long) As Boolean
    Dim top As Long
    Dim nameP As Long
    Dim loadedP As Long
    Dim gNameDotP As Long
    Dim stackMsgP As Long

    top = lua_gettop(L)
    lua_getinfo L, "f", ar                         ' push function
    loadedP = AllocCStringA(LUA_LOADED_TABLE)
    lua_getfield L, LUA_REGISTRYINDEX, loadedP
    MemFree loadedP
    stackMsgP = AllocCStringA("not enough stack")
    luaL_checkstack L, 6, stackMsgP
    MemFree stackMsgP
    If tbFindfield(L, top + 1, 2) Then
        nameP = lua_tostring(L, -1)
        gNameDotP = AllocCStringA(LUA_GNAME & ".")
        If crt_strncmp(nameP, gNameDotP, 3) = 0 Then
            lua_pushstring L, nameP + 3            ' drop the '_G.' prefix
            lua_remove L, -2
        End If
        MemFree gNameDotP
        lua_copy L, -1, top + 1
        lua_settop L, top + 1
        tbPushglobalfuncname = True
    Else
        lua_settop L, top
        tbPushglobalfuncname = False
    End If
End Function

' lauxlib.c:101  static void pushfuncname (lua_State *L, lua_Debug *ar)
Private Sub tbPushfuncname(ByVal L As Long, ByVal ar As Long)
    Dim p As Long

    If tbPushglobalfuncname(L, ar) Then
        luaO_pushfstring1 L, "function '%s'", lua_tostring(L, -1)
        lua_remove L, -2
    ElseIf MemGetByte(MemGetLong(ar + DB_NAMEWHAT)) <> 0 Then
        luaO_pushfstring2 L, "%s '%s'", MemGetLong(ar + DB_NAMEWHAT), _
                          MemGetLong(ar + DB_NAME)
    ElseIf MemGetByte(MemGetLong(ar + DB_WHAT)) = Asc("m") Then
        p = AllocCStringA("main chunk")
        lua_pushstring L, p
        MemFree p
    ElseIf MemGetByte(MemGetLong(ar + DB_WHAT)) <> Asc("C") Then
        luaO_pushfstring2 L, "function <%s:%d>", ar + DB_SHORT_SRC, _
                          MemGetLong(ar + DB_LINEDEFINED)
    Else
        p = AllocCStringA("?")
        lua_pushstring L, p
        MemFree p
    End If
End Sub

' lauxlib.c:117  static int lastlevel (lua_State *L)
Private Function tbLastlevel(ByVal L As Long) As Long
    Dim ar As Long
    Dim li As Long
    Dim le As Long
    Dim m As Long

    ar = MemAllocZero(DB_SIZE)
    li = 1
    le = 1
    Do While lua_getstack(L, le, ar) <> 0
        li = le
        le = le * 2
    Loop
    Do While li < le
        m = (li + le) \ 2
        If lua_getstack(L, m, ar) <> 0 Then
            li = m + 1
        Else
            le = m
        End If
    Loop
    MemFree ar
    tbLastlevel = le - 1
End Function

' lauxlib.c:132  LUALIB_API void luaL_traceback (lua_State *L, lua_State *L1,
'                                                const char *msg, int level)
Public Sub luaL_traceback(ByVal L As Long, ByVal L1 As Long, ByVal msgP As Long, _
                          ByVal level As Long)
    Dim B As Long
    Dim ar As Long
    Dim last As Long
    Dim limit2show As Long
    Dim n As Long
    Dim hdrP As Long
    Dim tailP As Long

    ar = MemAllocZero(DB_SIZE)
    last = tbLastlevel(L1)
    If last - level > LEVELS1 + LEVELS2 Then
        limit2show = LEVELS1
    Else
        limit2show = -1
    End If
    B = MemAllocZero(LB_TOTAL_SIZE)
    luaL_buffinit L, B
    If msgP <> 0 Then
        luaL_addstring B, msgP
        luaL_addchar B, 10                          ' '\n'
    End If
    hdrP = AllocCStringA("stack traceback:")
    luaL_addstring B, hdrP
    MemFree hdrP
    Do While lua_getstack(L1, level, ar) <> 0
        level = level + 1
        n = limit2show
        limit2show = limit2show - 1
        If n = 0 Then                               ' too many levels?
            n = last - level - LEVELS2 + 1          ' levels to skip
            luaO_pushfstring1 L, Chr$(10) & Chr$(9) & "..." & Chr$(9) & _
                                  "(skipping %d levels)", n
            luaL_addvalue B
            level = level + n
        Else
            lua_getinfo L1, "Slnt", ar
            If MemGetLong(ar + DB_CURRENTLINE) <= 0 Then
                luaO_pushfstring1 L, Chr$(10) & Chr$(9) & "%s: in ", _
                                    ar + DB_SHORT_SRC
            Else
                luaO_pushfstring2 L, Chr$(10) & Chr$(9) & "%s:%d: in ", _
                                    ar + DB_SHORT_SRC, MemGetLong(ar + DB_CURRENTLINE)
            End If
            luaL_addvalue B
            tbPushfuncname L, ar
            luaL_addvalue B
            If MemGetByte(ar + DB_ISTAILCALL) <> 0 Then
                tailP = AllocCStringA(Chr$(10) & Chr$(9) & "(...tail calls...)")
                luaL_addstring B, tailP
                MemFree tailP
            End If
        End If
    Loop
    luaL_pushresult B
    MemFree B
    MemFree ar
End Sub
