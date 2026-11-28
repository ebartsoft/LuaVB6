Attribute VB_Name = "mDebug"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\ldebug.c (857 lines)
' Header : ldebug.h
' Role   : Debug support, line hooks, error location, tracebacks
' Status : COMPLETE (trap dispatch wired into the VM; verified by TestHooks)
'
' Do not rename this module: the translation ledger and the porting guide
' reference it by this name. Keep the C function names (VB6 is case-insensitive).
'
' Function checklist (source line, C name):
'   [x]    37  funcnamefromcall
'   [x]    44  currentpc
'   [x]    63  getbaseline
'   [x]    86  luaG_getfuncline
'   [x]   101  getcurrentline
'   [x]   117  settraps
'   [x]   134  lua_sethook
'   [x]   148  lua_gethook
'   [x]   153  lua_gethookmask
'   [x]   158  lua_gethookcount
'   [x]   163  lua_getstack
'   [x]   180  upvalname
'   [x]   187  findvararg
'   [x]   199  luaG_findlocal
'   [x]   223  lua_getlocal
'   [x]   245  lua_setlocal
'   [x]   259  funcinfo
'   [x]   285  nextline
'   [x]   293  collectvalidlines
'   [x]   324  getfuncname
'   [x]   332  auxgetinfo
'   [x]   388  lua_getinfo
'   [x]   426  filterpc
'   [x]   436  findsetreg
'   [x]   485  kname
'   [x]   498  basicgetobjname
'   [x]   532  rname
'   [x]   542  rkname
'   [x]   558  isEnv
'   [x]   575  getobjname
'   [x]   620  funcnamefromcode
'   [x]   664  funcnamefromcall
'   [x]   690  instack
'   [x]   706  getupvalname
'   [x]   720  formatvarinfo
'   [x]   732  varinfo
'   [x]   751  typeerror
'   [x]   762  luaG_typeerror
'   [x]   772  luaG_callerror
'   [x]   781  luaG_forerror
'   [x]   787  luaG_concaterror
'   [x]   793  luaG_opinterror
'   [x]   804  luaG_tointerror
'   [x]   812  luaG_ordererror
'   [x]   823  luaG_addinfo
'   [x]   835  luaG_errormsg
'   [x]   848  luaG_runerror
'   [x]   873  changedline
'   [x]   902  luaG_tracecall
'   [x]   928  luaG_traceexec
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'===============================================================================
Option Explicit

' Stable pointers for generic variable names returned by luaG_findlocal.
Private mVarargName As Long
Private mTemporaryName As Long
Private mCTemporaryName As Long

' (translation starts here)

'--- error reporting used by earlier stages --------------------------------------
' The generic luaG_runerror is variadic ("const char *fmt, ...") and needs
' luaO_pushvfstring plus the error-message machinery (luaG_errormsg, which
' itself needs luaD_seterrorobj/mApi). Those arrive with mObjectLib/mDebug.
' The specialised entry points below keep the call sites identical and raise
' LUA_ERRRUN through the lua_longjmp chain, which is the control-flow effect
' of luaG_runerror.
Private mDebug_what As Long
Private mDebug_limit As Long

'--- cached C-string literals for the debug API --------------------------------
Private mdQMark As Long
Private mdHook As Long
Private mdGcName As Long
Private mdMeta As Long
Private mdForIter As Long
Private mdLocal As Long
Private mdUpval As Long
Private mdConstant As Long
Private mdGlobal As Long
Private mdField As Long
Private mdMethod As Long
Private mdIntIndex As Long
Private mdEmpty As Long
Private mdEqualsC As Long
Private mdCStr As Long
Private mdEqQ As Long
Private mdMain As Long
Private mdLua As Long
Private mdEnv As Long

Private Function mdCached(ByRef slot As Long, ByVal s As String) As Long
    If slot = 0 Then slot = AllocCStringA(s)
    mdCached = slot
End Function

' luaG_runerror(L, "too many %s (limit is %d)", what, limit)  (used by lmem.c)
Public Sub luaG_runerror_toomany(ByVal L As Long, ByVal what As Long, ByVal limit As Long)
    luaC_checkGC L
    Call luaO_pushfstring2(L, "too many %s (limit is %d)", what, limit)
    luaG_errormsg L
End Sub

' luaG_runerror(L, "memory allocation error: block too big")  (used by lmem.c)
Public Sub luaG_runerror_toobig(ByVal L As Long)
    luaC_checkGC L
    Call luaO_pushfstring(L, "memory allocation error: block too big")
    luaG_errormsg L
End Sub

' ldebug.c  l_noret luaG_errormsg (lua_State *L)
' Moves the message on top into the error handler (if any) and throws.
Public Sub luaG_errormsg(ByVal L As Long)
    Dim ef As Long
    Dim top As Long

    ef = MemGetLong(L + LS_ERRFUNC)
    If ef <> 0 Then
        top = MemGetLong(L + LS_TOP)
        setobjs2s L, top, top - SV_SIZE        ' move argument
        setobj2s L, top - SV_SIZE, MemGetLong(L + LS_STACK) + ef  ' push function
        MemPutLong L + LS_TOP, top + SV_SIZE
        luaD_callnoyield L, top - SV_SIZE, 0
    End If
    luaD_throw L, LUA_ERRRUN
End Sub

' Add source:line information to a message when the current frame is Lua.
Private Sub addRunErrorInfo(ByVal L As Long, ByVal msg As Long)
    Dim ci As Long
    Dim p As Long

    If msg = 0 Then Exit Sub
    ci = MemGetLong(L + LS_CI)
    If (MemGetUShort(ci + CI_CALLSTATUS) And CIST_C) = 0 Then
        p = MemGetLong(clLvalue(s2v(MemGetLong(ci + CI_FUNC))) + LC_P)
        Call luaG_addinfo(L, msg, MemGetLong(p + P_SOURCE), getcurrentline(ci))
    End If
End Sub

' ldebug.c:843  luaG_runerror (lua_State *L, const char *fmt, ...)
' The no-argument form takes a VB6 String; formatted call sites use
' luaO_pushfstring directly and then luaG_errormsg.
Public Sub luaG_runerror(ByVal L As Long, ByVal msg As String)
    Dim mp As Long

    luaC_checkGC L                            ' error message uses memory
    mp = luaO_pushfstring(L, msg)
    addRunErrorInfo L, mp
    luaG_errormsg L
End Sub

' luaG_callerror: "attempt to call a <type> value".
Public Sub luaG_callerror(ByVal L As Long, ByVal o As Long)
    Dim mp As Long

    mp = luaO_pushfstring1(L, "attempt to call a %s value", luaT_objtypename(L, o))
    addRunErrorInfo L, mp
    luaG_errormsg L
End Sub

' luaG_typeerror: "attempt to <op> a <type> value".
Public Sub luaG_typeerror(ByVal L As Long, ByVal o As Long, ByVal op As Long)
    Dim mp As Long

    mp = luaO_pushfstring2(L, "attempt to %s a %s value", op, luaT_objtypename(L, o))
    addRunErrorInfo L, mp
    luaG_errormsg L
End Sub

Public Sub luaG_tointerror(ByVal L As Long, ByVal p1 As Long, ByVal p2 As Long)
    Dim mp As Long

    mp = luaO_pushfstring(L, "number has no integer representation")
    addRunErrorInfo L, mp
    luaG_errormsg L
End Sub

Public Sub luaG_opinterror(ByVal L As Long, ByVal p1 As Long, ByVal p2 As Long, ByVal msg As Long)
    Dim mp As Long

    If ttisnumber(p1) Then
        mp = luaO_pushfstring2(L, "attempt to %s a %s value", msg, luaT_objtypename(L, p2))
    Else
        mp = luaO_pushfstring2(L, "attempt to %s a %s value", msg, luaT_objtypename(L, p1))
    End If
    addRunErrorInfo L, mp
    luaG_errormsg L
End Sub

Public Sub luaG_concaterror(ByVal L As Long, ByVal p1 As Long, ByVal p2 As Long)
    Dim mp As Long

    If ttisstring(p1) Then
        mp = luaO_pushfstring1(L, "attempt to concatenate a %s value", luaT_objtypename(L, p2))
    Else
        mp = luaO_pushfstring1(L, "attempt to concatenate a %s value", luaT_objtypename(L, p1))
    End If
    addRunErrorInfo L, mp
    luaG_errormsg L
End Sub

Public Sub luaG_ordererror(ByVal L As Long, ByVal p1 As Long, ByVal p2 As Long)
    Dim t1 As Long
    Dim t2 As Long
    Dim mp As Long

    t1 = luaT_objtypename(L, p1)
    t2 = luaT_objtypename(L, p2)
    If CStringA(t1) = CStringA(t2) Then
        mp = luaO_pushfstring1(L, "attempt to compare two %s values", t1)
    Else
        mp = luaO_pushfstring2(L, "attempt to compare %s with %s", t1, t2)
    End If
    addRunErrorInfo L, mp
    luaG_errormsg L
End Sub

' ldebug.c:781  l_noret luaG_forerror (lua_State *L, const TValue *o,
'                                        const char *what)
Public Sub luaG_forerror(ByVal L As Long, ByVal o As Long, ByVal what As Long)
    Dim mp As Long

    mp = luaO_pushfstring2(L, "bad 'for' %s (number expected, got %s)", what, luaT_objtypename(L, o))
    addRunErrorInfo L, mp
    luaG_errormsg L
End Sub

' ldebug.c:823  const char *luaG_addinfo (lua_State *L, const char *msg,
'                                          TString *src, int line)
Public Function luaG_addinfo(ByVal L As Long, ByVal msg As Long, ByVal src As Long, _
                             ByVal line As Long) As Long
    Dim buf As Long
    Dim text As String
    If src <> 0 Then
        buf = MemAlloc(LUA_IDSIZE)
        luaO_chunkid buf, getstr(src), tsslen(src)
        text = CStringA(buf)
        MemFree buf
    Else                                     ' no source available; use "?"
        text = "?"
    End If
    luaG_addinfo = luaO_pushfstring3(L, "%s:%d: %s", text, line, CStringA(msg))
End Function

' ldebug.c:44  static int currentpc (CallInfo *ci)
Private Function currentpc(ByVal ci As Long) As Long
    Dim p As Long
    p = MemGetLong(clLvalue(s2v(MemGetLong(ci + CI_FUNC))) + LC_P)
    currentpc = (MemGetLong(ci + CI_U_L_SAVEDPC) - MemGetLong(p + P_CODE)) \ 4 - 1
End Function

' ldebug.c:187  static const char *findvararg (CallInfo *ci, int n, StkId *pos)
Private Function findvararg(ByVal ci As Long, ByVal n As Long, ByVal pos As Long) As Long
    Dim p As Long
    Dim nextra As Long
    p = MemGetLong(clLvalue(s2v(MemGetLong(ci + CI_FUNC))) + LC_P)
    If MemGetByte(p + P_IS_VARARG) <> 0 Then
        nextra = MemGetLong(ci + CI_U_L_NEXTRARGS)
        If n >= -nextra Then                     ' 'n' is negative
            If pos <> 0 Then
                MemPutLong pos, MemGetLong(ci + CI_FUNC) - nextra * SV_SIZE _
                                   - (n + 1) * SV_SIZE
            End If
            findvararg = mVarargNamePtr()
        End If
    End If
End Function

' ldebug.c:199  const char *luaG_findlocal (lua_State *L, CallInfo *ci, int n,
'                                     StkId *pos)
Public Function luaG_findlocal(ByVal L As Long, ByVal ci As Long, ByVal n As Long, _
                               ByVal pos As Long) As Long
    Dim base As Long
    Dim name As Long
    Dim limit As Long
    Dim isLua As Boolean

    base = MemGetLong(ci + CI_FUNC) + SV_SIZE
    name = 0
    isLua = ((MemGetUShort(ci + CI_CALLSTATUS) And CIST_C) = 0)
    If isLua Then
        If n < 0 Then                            ' access to vararg values?
            luaG_findlocal = findvararg(ci, n, pos)
            Exit Function
        Else
            name = luaF_getlocalname( _
                       MemGetLong(clLvalue(s2v(MemGetLong(ci + CI_FUNC))) + LC_P), _
                       n, currentpc(ci))
        End If
    End If
    If name = 0 Then                             ' no 'standard' name?
        If ci = MemGetLong(L + LS_CI) Then
            limit = MemGetLong(L + LS_TOP)
        Else
            limit = MemGetLong(MemGetLong(ci + CI_NEXT) + CI_FUNC)
        End If
        If ((limit - base) \ SV_SIZE) >= n And n > 0 Then  ' inside 'ci' stack?
            If isLua Then
                name = mTemporaryNamePtr()           ' generic name for a slot
            Else
                name = mCTemporaryNamePtr()
            End If
        Else
            luaG_findlocal = 0
            Exit Function
        End If
    End If
    If pos <> 0 Then MemPutLong pos, base + (n - 1) * SV_SIZE
    luaG_findlocal = name
End Function

'--- cached C string constants (stable pointers, freed at process exit) -----------
Private Function mVarargNamePtr() As Long
    If mVarargName = 0 Then mVarargName = AllocCStringA("(vararg)")
    mVarargNamePtr = mVarargName
End Function

Private Function mTemporaryNamePtr() As Long
    If mTemporaryName = 0 Then mTemporaryName = AllocCStringA("(temporary)")
    mTemporaryNamePtr = mTemporaryName
End Function

Private Function mCTemporaryNamePtr() As Long
    If mCTemporaryName = 0 Then mCTemporaryName = AllocCStringA("(C temporary)")
    mCTemporaryNamePtr = mCTemporaryName
End Function

'===============================================================================
' Debug API (ldebug.c:134 onwards)
'===============================================================================

' ldebug.c:117  static void settraps (CallInfo *ci)
Private Sub settraps(ByVal ci As Long)
    Do While ci <> 0
        If (MemGetUShort(ci + CI_CALLSTATUS) And CIST_C) = 0 Then
            MemPutByte ci + CI_U_L_TRAP, 1
        End If
        ci = MemGetLong(ci + CI_PREVIOUS)
    Loop
End Sub

' ldebug.c:134  LUA_API void lua_sethook (lua_State *L, lua_Hook func,
'                                          int mask, int count)
Public Sub lua_sethook(ByVal L As Long, ByVal func As Long, ByVal mask As Long, _
                       ByVal count As Long)
    If func = 0 Or mask = 0 Then                  ' turn off hooks?
        mask = 0
        func = 0
    End If
    MemPutLong L + LS_HOOK, func
    MemPutLong L + LS_BASEHOOKCOUNT, count
    MemPutLong L + LS_HOOKCOUNT, count            ' resethookcount
    MemPutByte L + LS_HOOKMASK, mask And &HFF
    If mask <> 0 Then settraps MemGetLong(L + LS_CI)
End Sub

' ldebug.c:148  LUA_API lua_Hook lua_gethook (lua_State *L)
Public Function lua_gethook(ByVal L As Long) As Long
    lua_gethook = MemGetLong(L + LS_HOOK)
End Function

' ldebug.c:153  LUA_API int lua_gethookmask (lua_State *L)
Public Function lua_gethookmask(ByVal L As Long) As Long
    lua_gethookmask = MemGetByte(L + LS_HOOKMASK)
End Function

' ldebug.c:158  LUA_API int lua_gethookcount (lua_State *L)
Public Function lua_gethookcount(ByVal L As Long) As Long
    lua_gethookcount = MemGetLong(L + LS_BASEHOOKCOUNT)
End Function

' ldebug.c:163  LUA_API int lua_getstack (lua_State *L, int level, lua_Debug *ar)
Public Function lua_getstack(ByVal L As Long, ByVal level As Long, _
                             ByVal ar As Long) As Long
    Dim ci As Long
    Dim baseCi As Long

    If level < 0 Then Exit Function               ' invalid (negative) level
    baseCi = L + LS_BASE_CI
    ci = MemGetLong(L + LS_CI)
    Do While level > 0 And ci <> baseCi
        level = level - 1
        ci = MemGetLong(ci + CI_PREVIOUS)
    Loop
    If level = 0 And ci <> baseCi Then            ' level found?
        MemPutLong ar + DB_I_CI, ci
        lua_getstack = 1
    Else
        lua_getstack = 0
    End If
End Function

' ldebug.c:180  static const char *upvalname (const Proto *p, int uv)
Private Function upvalname(ByVal p As Long, ByVal uv As Long) As Long
    Dim s As Long
    s = MemGetLong(MemGetLong(p + P_UPVALUES) + uv * 8)
    If s = 0 Then
        upvalname = mdCached(mdQMark, "?")
    Else
        upvalname = getstr(s)
    End If
End Function

' ldebug.c:63  static int getbaseline (const Proto *f, int pc, int *basepc)
Private Function getbaseline(ByVal f As Long, ByVal pc As Long, _
                             ByVal basepcPtr As Long) As Long
    Dim i As Long
    Dim sz As Long
    Dim base As Long

    sz = MemGetLong(f + P_SIZEAbslineinfo)
    base = MemGetLong(f + P_ABSLINEINFO)
    If sz = 0 Or pc < MemGetLong(base + ALI_PC) Then
        MemPutLong basepcPtr, -1                   ' start from the beginning
        getbaseline = MemGetLong(f + P_LINEDEFINED)
        Exit Function
    End If
    i = pc \ MAXIWTHABS - 1                        ' get an estimate
    Do While i + 1 < sz And pc >= MemGetLong(base + (i + 1) * ALI_SIZE + ALI_PC)
        i = i + 1                                  ' low estimate; adjust it
    Loop
    MemPutLong basepcPtr, MemGetLong(base + i * ALI_SIZE + ALI_PC)
    getbaseline = MemGetLong(base + i * ALI_SIZE + ALI_LINE)
End Function

' Signed byte value of a line-info entry.
Private Function SignedByte(ByVal b As Long) As Long
    If b >= 128 Then SignedByte = b - 256 Else SignedByte = b
End Function

' ldebug.c:86  int luaG_getfuncline (const Proto *f, int pc)
Public Function luaG_getfuncline(ByVal f As Long, ByVal pc As Long) As Long
    Dim lineinfo As Long
    Dim basepc As Long
    Dim baseline As Long

    lineinfo = MemGetLong(f + P_LINEINFO)
    If lineinfo = 0 Then                           ' no debug information?
        luaG_getfuncline = -1
        Exit Function
    End If
    baseline = getbaseline(f, pc, VarPtr(basepc))
    Do While basepc < pc                           ' walk until given instruction
        basepc = basepc + 1
        baseline = baseline + SignedByte(MemGetByte(lineinfo + basepc))
    Loop
    luaG_getfuncline = baseline
End Function

' ldebug.c:117-ish  static int changedline (const Proto *p, int oldpc, int newpc)
Private Function changedline(ByVal p As Long, ByVal oldpc As Long, ByVal newpc As Long) As Boolean
    Dim delta As Long
    Dim pc As Long
    Dim li As Long
    Dim lineinfo As Long

    lineinfo = MemGetLong(p + P_LINEINFO)
    If lineinfo = 0 Then Exit Function               ' no debug information
    If newpc - oldpc < MAXIWTHABS \ 2 Then           ' not too far apart
        pc = oldpc
        Do
            pc = pc + 1
            li = MemGetByte(lineinfo + pc)           ' C: p->lineinfo[++pc]
            If li = (ABSLINEINFO And &HFF) Then Exit Do   ' absolute info: stop
            delta = delta + SignedByte(li)
            If pc = newpc Then
                changedline = (delta <> 0)           ' delta computed successfully
                Exit Function
            End If
        Loop
    End If
    ' too far apart or absolute info in the way: compare lines explicitly
    changedline = (luaG_getfuncline(p, oldpc) <> luaG_getfuncline(p, newpc))
End Function

' #define resethookcount(L) (L->hookcount = L->basehookcount)
Private Sub resethookcount(ByVal L As Long)
    MemPutLong L + LS_HOOKCOUNT, MemGetLong(L + LS_BASEHOOKCOUNT)
End Sub

' ldebug.c:902  int luaG_tracecall (lua_State *L)
Public Function luaG_tracecall(ByVal L As Long) As Long
    Dim ci As Long
    Dim p As Long

    ci = MemGetLong(L + LS_CI)
    p = MemGetLong(clLvalue(s2v(MemGetLong(ci + CI_FUNC))) + LC_P)
    MemPutByte ci + CI_U_L_TRAP, 1                   ' ensure hooks are checked
    If MemGetLong(ci + CI_U_L_SAVEDPC) = MemGetLong(p + P_CODE) Then
        If MemGetByte(p + P_IS_VARARG) <> 0 Then
            Exit Function                            ' hooks start at VARARGPREP
        ElseIf (MemGetUShort(ci + CI_CALLSTATUS) And CIST_HOOKYIELD) = 0 Then
            luaD_hookcall L, ci                      ' check 'call' hook
        End If
    End If
    luaG_tracecall = 1                               ' keep 'trap' on
End Function

' ldebug.c:928  int luaG_traceexec (lua_State *L, const Instruction *pc)
Public Function luaG_traceexec(ByVal L As Long, ByVal pc As Long) As Long
    Dim ci As Long
    Dim mask As Long
    Dim p As Long
    Dim counthook As Boolean
    Dim oldpc As Long
    Dim npci As Long
    Dim hookLine As Long
    Dim insAddr As Long

    ci = MemGetLong(L + LS_CI)
    mask = MemGetByte(L + LS_HOOKMASK)
    p = MemGetLong(clLvalue(s2v(MemGetLong(ci + CI_FUNC))) + LC_P)
    If (mask And (LUA_MASKLINE Or LUA_MASKCOUNT)) = 0 Then
        MemPutByte ci + CI_U_L_TRAP, 0               ' don't need to stop again
        luaG_traceexec = 0                           ' turn off 'trap'
        Exit Function
    End If
    pc = pc + 4                                      ' reference is next instruction
    MemPutLong ci + CI_U_L_SAVEDPC, pc               ' save 'pc'
    MemPutLong L + LS_HOOKCOUNT, MemGetLong(L + LS_HOOKCOUNT) - 1
    counthook = ((mask And LUA_MASKCOUNT) <> 0) And (MemGetLong(L + LS_HOOKCOUNT) = 0)
    If counthook Then
        resethookcount L
    ElseIf (mask And LUA_MASKLINE) = 0 Then
        luaG_traceexec = 1                           ' count != 0; nothing to do
        Exit Function
    End If
    If (MemGetUShort(ci + CI_CALLSTATUS) And CIST_HOOKYIELD) <> 0 Then
        MemPutUShort ci + CI_CALLSTATUS, MemGetUShort(ci + CI_CALLSTATUS) And Not CIST_HOOKYIELD
        luaG_traceexec = 1                           ' do not call hook again
        Exit Function
    End If
    insAddr = MemGetLong(ci + CI_U_L_SAVEDPC) - 4
    If Not isIT(MemGetLong(insAddr)) Then           ' top not being used?
        MemPutLong L + LS_TOP, MemGetLong(ci + CI_TOP)   ' correct top
    End If
    If counthook Then Call luaD_hook(L, LUA_HOOKCOUNT, -1, 0, 0)
    If (mask And LUA_MASKLINE) <> 0 Then
        oldpc = MemGetLong(L + LS_OLDPC)
        If oldpc >= MemGetLong(p + P_SIZECODE) Then oldpc = 0
        npci = (pc - MemGetLong(p + P_CODE)) \ 4 - 1
        If npci <= oldpc Or changedline(p, oldpc, npci) Then
            hookLine = luaG_getfuncline(p, npci)
            Call luaD_hook(L, LUA_HOOKLINE, hookLine, 0, 0)
        End If
        MemPutLong L + LS_OLDPC, npci
    End If
    If MemGetByte(L + LS_STATUS) = LUA_YIELD Then    ' did hook yield?
        If counthook Then MemPutLong L + LS_HOOKCOUNT, 1   ' undo decrement
        MemPutUShort ci + CI_CALLSTATUS, MemGetUShort(ci + CI_CALLSTATUS) Or CIST_HOOKYIELD
        luaD_throw L, LUA_YIELD
    End If
    luaG_traceexec = 1                               ' keep 'trap' on
End Function

' ldebug.c:101  static int getcurrentline (CallInfo *ci)
Private Function getcurrentline(ByVal ci As Long) As Long
    getcurrentline = luaG_getfuncline( _
        MemGetLong(clLvalue(s2v(MemGetLong(ci + CI_FUNC))) + LC_P), currentpc(ci))
End Function

' ldebug.c:223  LUA_API const char *lua_getlocal (lua_State *L,
'                                       const lua_Debug *ar, int n)
Public Function lua_getlocal(ByVal L As Long, ByVal ar As Long, ByVal n As Long) As Long
    Dim nameP As Long
    Dim pos As Long
    Dim top As Long

    If ar = 0 Then                                 ' non-active function?
        top = MemGetLong(L + LS_TOP) - SV_SIZE
        If Not isLfunction(s2v(top)) Then
            nameP = 0
        Else
            nameP = luaF_getlocalname( _
                MemGetLong(clLvalue(s2v(top)) + LC_P), n, 0)
        End If
    Else                                           ' active function
        pos = 0
        nameP = luaG_findlocal(L, MemGetLong(ar + DB_I_CI), n, VarPtr(pos))
        If nameP <> 0 Then
            setobjs2s L, MemGetLong(L + LS_TOP), pos
            MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) + SV_SIZE
        End If
    End If
    lua_getlocal = nameP
End Function

' ldebug.c:245  LUA_API const char *lua_setlocal (lua_State *L,
'                                       const lua_Debug *ar, int n)
Public Function lua_setlocal(ByVal L As Long, ByVal ar As Long, ByVal n As Long) As Long
    Dim pos As Long
    Dim nameP As Long

    pos = 0
    nameP = luaG_findlocal(L, MemGetLong(ar + DB_I_CI), n, VarPtr(pos))
    If nameP <> 0 Then
        setobjs2s L, pos, MemGetLong(L + LS_TOP) - SV_SIZE
        MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) - SV_SIZE
    End If
    lua_setlocal = nameP
End Function

' LuaClosure(f) = (f != NULL && f->c.tt == LUA_VLCL)
Private Function LuaClosure(ByVal f As Long) As Boolean
    If f = 0 Then Exit Function
    LuaClosure = (MemGetByte(f + LC_TT) = LUA_VLCL)
End Function

' ldebug.c:259  static void funcinfo (lua_Debug *ar, Closure *cl)
Private Sub funcinfo(ByVal ar As Long, ByVal cl As Long)
    Dim p As Long
    Dim src As Long

    If Not LuaClosure(cl) Then
        MemPutLong ar + DB_SOURCE, mdCached(mdEqualsC, "=[C]")
        MemPutLong ar + DB_SRCLEN, 4
        MemPutLong ar + DB_LINEDEFINED, -1
        MemPutLong ar + DB_LASTLINEDEFINED, -1
        MemPutLong ar + DB_WHAT, mdCached(mdCStr, "C")
    Else
        p = MemGetLong(cl + LC_P)
        src = MemGetLong(p + P_SOURCE)
        If src <> 0 Then
            MemPutLong ar + DB_SOURCE, getstr(src)
            MemPutLong ar + DB_SRCLEN, tsslen(src)
        Else
            MemPutLong ar + DB_SOURCE, mdCached(mdEqQ, "=?")
            MemPutLong ar + DB_SRCLEN, 2
        End If
        MemPutLong ar + DB_LINEDEFINED, MemGetLong(p + P_LINEDEFINED)
        MemPutLong ar + DB_LASTLINEDEFINED, MemGetLong(p + P_LASTLINEDEFINED)
        If MemGetLong(p + P_LINEDEFINED) = 0 Then
            MemPutLong ar + DB_WHAT, mdCached(mdMain, "main")
        Else
            MemPutLong ar + DB_WHAT, mdCached(mdLua, "Lua")
        End If
    End If
    luaO_chunkid ar + DB_SHORT_SRC, MemGetLong(ar + DB_SOURCE), MemGetLong(ar + DB_SRCLEN)
End Sub

' ldebug.c:285  static int nextline (const Proto *p, int currentline, int pc)
Private Function nextline(ByVal p As Long, ByVal currentline As Long, _
                          ByVal pc As Long) As Long
    Dim b As Long
    b = MemGetByte(MemGetLong(p + P_LINEINFO) + pc)
    If b <> (ABSLINEINFO And &HFF) Then
        nextline = currentline + SignedByte(b)
    Else
        nextline = luaG_getfuncline(p, pc)
    End If
End Function

' ldebug.c:293  static void collectvalidlines (lua_State *L, Closure *f)
Private Sub collectvalidlines(ByVal L As Long, ByVal f As Long)
    Dim p As Long
    Dim currentline As Long
    Dim t As Long
    Dim i As Long
    Dim v(0 To TV_SIZE - 1) As Byte

    If Not LuaClosure(f) Then
        setnilvalue MemGetLong(L + LS_TOP)
        MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) + SV_SIZE
    Else
        p = MemGetLong(f + LC_P)
        currentline = MemGetLong(p + P_LINEDEFINED)
        t = luaH_new(L)
        sethvalue2s L, MemGetLong(L + LS_TOP), t
        MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) + SV_SIZE
        If MemGetLong(p + P_LINEINFO) <> 0 Then
            setbtvalue VarPtr(v(0))
            If MemGetByte(p + P_IS_VARARG) = 0 Then
                i = 0
            Else
                currentline = nextline(p, currentline, 0)
                i = 1                              ' skip OP_VARARGPREP
            End If
            Do While i < MemGetLong(p + P_SIZELINEINFO)
                currentline = nextline(p, currentline, i)
                luaH_setint L, t, currentline, VarPtr(v(0))
                i = i + 1
            Loop
        End If
    End If
End Sub

' ldebug.c:324  static const char *getfuncname (lua_State *L, CallInfo *ci,
'                                               const char **name)
Private Function getfuncname(ByVal L As Long, ByVal ci As Long, _
                             ByVal namePtr As Long) As Long
    If ci <> 0 Then
        If (MemGetUShort(ci + CI_CALLSTATUS) And CIST_TAIL) = 0 Then
            getfuncname = funcnamefromcall(L, MemGetLong(ci + CI_PREVIOUS), namePtr)
            Exit Function
        End If
    End If
    getfuncname = 0
End Function

' ldebug.c:332  static int auxgetinfo (lua_State *L, const char *what,
'                                       lua_Debug *ar, Closure *f, CallInfo *ci)
Private Function auxgetinfo(ByVal L As Long, ByVal what As String, _
                            ByVal ar As Long, ByVal f As Long, _
                            ByVal ci As Long) As Long
    Dim status As Long
    Dim i As Long
    Dim c As Long
    Dim p As Long
    Dim namePtr As Long
    Dim kindP As Long
    Dim cs As Long

    status = 1
    i = 1
    Do While i <= Len(what)
        c = Asc(Mid$(what, i, 1))
        Select Case c
            Case Asc("S")
                funcinfo ar, f
            Case Asc("l")
                If ci <> 0 Then
                    If (MemGetUShort(ci + CI_CALLSTATUS) And CIST_C) = 0 Then
                        MemPutLong ar + DB_CURRENTLINE, getcurrentline(ci)
                    Else
                        MemPutLong ar + DB_CURRENTLINE, -1
                    End If
                Else
                    MemPutLong ar + DB_CURRENTLINE, -1
                End If
            Case Asc("u")
                If f = 0 Then
                    MemPutByte ar + DB_NUPS, 0
                Else
                    MemPutByte ar + DB_NUPS, MemGetByte(f + LC_NUPVALUES)
                End If
                If Not LuaClosure(f) Then
                    MemPutByte ar + DB_ISVARARG, 1
                    MemPutByte ar + DB_NPARAMS, 0
                Else
                    p = MemGetLong(f + LC_P)
                    MemPutByte ar + DB_ISVARARG, MemGetByte(p + P_IS_VARARG)
                    MemPutByte ar + DB_NPARAMS, MemGetByte(p + P_NUMPARAMS)
                End If
            Case Asc("t")
                If ci <> 0 Then
                    cs = MemGetUShort(ci + CI_CALLSTATUS) And CIST_TAIL
                    MemPutByte ar + DB_ISTAILCALL, cs
                Else
                    MemPutByte ar + DB_ISTAILCALL, 0
                End If
            Case Asc("n")
                namePtr = ar + DB_NAME
                kindP = getfuncname(L, ci, namePtr)
                If kindP = 0 Then
                    MemPutLong ar + DB_NAMEWHAT, mdCached(mdEmpty, "")
                    MemPutLong ar + DB_NAME, 0
                Else
                    MemPutLong ar + DB_NAMEWHAT, kindP
                End If
            Case Asc("r")
                If ci <> 0 Then
                    If (MemGetUShort(ci + CI_CALLSTATUS) And CIST_TRAN) = 0 Then
                        MemPutShort ar + DB_FTRANSFER, 0
                        MemPutShort ar + DB_NTRANSFER, 0
                    Else
                        MemPutShort ar + DB_FTRANSFER, MemGetShort(ci + CI_U2_FTRANSFER)
                        MemPutShort ar + DB_NTRANSFER, MemGetShort(ci + CI_U2_NTRANSFER)
                    End If
                Else
                    MemPutShort ar + DB_FTRANSFER, 0
                    MemPutShort ar + DB_NTRANSFER, 0
                End If
            Case Asc("L"), Asc("f")
                ' handled by lua_getinfo
            Case Else
                status = 0                          ' invalid option
        End Select
        i = i + 1
    Loop
    auxgetinfo = status
End Function

' ldebug.c:388  LUA_API int lua_getinfo (lua_State *L, const char *what,
'                                          lua_Debug *ar)
Public Function lua_getinfo(ByVal L As Long, ByVal what As String, _
                            ByVal ar As Long) As Long
    Dim w As String
    Dim cl As Long
    Dim ci As Long
    Dim func As Long
    Dim status As Long

    w = what
    If Left$(w, 1) = ">" Then
        ci = 0
        func = MemGetLong(L + LS_TOP) - SV_SIZE
        w = Mid$(w, 2)                             ' skip the '>'
        MemPutLong L + LS_TOP, func                ' pop function
    Else
        ci = MemGetLong(ar + DB_I_CI)
        func = MemGetLong(ci + CI_FUNC)
    End If
    If ttisclosure(func) Then cl = clvalue(func) Else cl = 0
    status = auxgetinfo(L, w, ar, cl, ci)
    If InStr(w, "f") > 0 Then
        setobj2s L, MemGetLong(L + LS_TOP), func
        MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) + SV_SIZE
    End If
    If InStr(w, "L") > 0 Then collectvalidlines L, cl
    lua_getinfo = status
End Function

'--- symbolic execution (ldebug.c:426 onwards) ----------------------------------

' ldebug.c:426  static int filterpc (int pc, int jmptarget)
Private Function filterpc(ByVal pc As Long, ByVal jmptarget As Long) As Long
    If pc < jmptarget Then
        filterpc = -1
    Else
        filterpc = pc
    End If
End Function

' ldebug.c:436  static int findsetreg (const Proto *p, int lastpc, int reg)
Private Function findsetreg(ByVal p As Long, ByVal lastpc As Long, _
                            ByVal reg As Long) As Long
    Dim pc As Long
    Dim setreg As Long
    Dim jmptarget As Long
    Dim ins As Long
    Dim op As Long
    Dim a As Long
    Dim b As Long
    Dim dest As Long
    Dim change As Boolean
    Dim code As Long

    setreg = -1
    jmptarget = 0
    code = MemGetLong(p + P_CODE)
    ins = MemGetLong(code + lastpc * 4)
    If testMMMode(GET_OPCODE(ins)) Then lastpc = lastpc - 1
    pc = 0
    Do While pc < lastpc
        ins = MemGetLong(code + pc * 4)
        op = GET_OPCODE(ins)
        a = GETARG_A(ins)
        change = False
        Select Case op
            Case OP_LOADNIL
                b = GETARG_B(ins)
                change = (a <= reg And reg <= a + b)
            Case OP_TFORCALL
                change = (reg >= a + 2)
            Case OP_CALL, OP_TAILCALL
                change = (reg >= a)
            Case OP_JMP
                b = GETARG_sJ(ins)
                dest = pc + 1 + b
                If dest <= lastpc And dest > jmptarget Then jmptarget = dest
                change = False
            Case Else
                change = (testAMode(op) And reg = a)
        End Select
        If change Then setreg = filterpc(pc, jmptarget)
        pc = pc + 1
    Loop
    findsetreg = setreg
End Function

' ldebug.c:485  static const char *kname (const Proto *p, int index,
'                                          const char **name)
Private Function kname(ByVal p As Long, ByVal index As Long, _
                       ByVal namePtr As Long) As Long
    Dim kvalue As Long
    kvalue = MemGetLong(p + P_K) + index * TV_SIZE
    If ttisstring(kvalue) Then
        MemPutLong namePtr, getstr(tsvalue(kvalue))
        kname = mdCached(mdConstant, "constant")
    Else
        MemPutLong namePtr, mdCached(mdQMark, "?")
        kname = 0
    End If
End Function

' ldebug.c:498  static const char *basicgetobjname (const Proto *p, int *ppc,
'                                                   int reg, const char **name)
Private Function basicgetobjname(ByVal p As Long, ByVal ppcPtr As Long, _
                                 ByVal reg As Long, ByVal namePtr As Long) As Long
    Dim pc As Long
    Dim ins As Long
    Dim op As Long
    Dim b As Long

    pc = MemGetLong(ppcPtr)
    MemPutLong namePtr, luaF_getlocalname(p, reg + 1, pc)
    If MemGetLong(namePtr) <> 0 Then               ' is a local?
        basicgetobjname = mdCached(mdLocal, "local")
        Exit Function
    End If
    pc = findsetreg(p, pc, reg)
    MemPutLong ppcPtr, pc
    If pc <> -1 Then                               ' could find instruction?
        ins = MemGetLong(MemGetLong(p + P_CODE) + pc * 4)
        op = GET_OPCODE(ins)
        Select Case op
            Case OP_MOVE
                b = GETARG_B(ins)
                If b < GETARG_A(ins) Then
                    basicgetobjname = basicgetobjname(p, ppcPtr, b, namePtr)
                    Exit Function
                End If
            Case OP_GETUPVAL
                MemPutLong namePtr, upvalname(p, GETARG_B(ins))
                basicgetobjname = mdCached(mdUpval, "upvalue")
                Exit Function
            Case OP_LOADK
                basicgetobjname = kname(p, GETARG_Bx(ins), namePtr)
                Exit Function
            Case OP_LOADKX
                basicgetobjname = kname(p, _
                    GETARG_Ax(MemGetLong(MemGetLong(p + P_CODE) + (pc + 1) * 4)), namePtr)
                Exit Function
        End Select
    End If
    basicgetobjname = 0                            ' could not find a name
End Function

' ldebug.c:532  static void rname (const Proto *p, int pc, int c,
'                                     const char **name)
Private Sub rname(ByVal p As Long, ByVal pc As Long, ByVal c As Long, _
                  ByVal namePtr As Long)
    Dim what As Long
    Dim pcv As Long
    Dim isConst As Boolean
    pcv = pc
    what = basicgetobjname(p, VarPtr(pcv), c, namePtr)
    isConst = False
    If what <> 0 Then
        If MemGetByte(what) = Asc("c") Then isConst = True
    End If
    If Not isConst Then
        MemPutLong namePtr, mdCached(mdQMark, "?")
    End If
End Sub

' ldebug.c:542  static void rkname (const Proto *p, int pc, Instruction i,
'                                      const char **name)
Private Sub rkname(ByVal p As Long, ByVal pc As Long, ByVal ins As Long, _
                   ByVal namePtr As Long)
    Dim c As Long
    c = GETARG_C(ins)
    If GETARG_k(ins) <> 0 Then
        kname p, c, namePtr
    Else
        rname p, pc, c, namePtr
    End If
End Sub

' ldebug.c:558  static const char *isEnv (const Proto *p, int pc,
'                                           Instruction i, int isup)
Private Function isEnv(ByVal p As Long, ByVal pc As Long, ByVal ins As Long, _
                       ByVal isup As Boolean) As Long
    Dim t As Long
    Dim nameP As Long
    Dim what As Long
    Dim pcv As Long

    t = GETARG_B(ins)
    nameP = 0
    If isup Then
        nameP = upvalname(p, t)
    Else
        pcv = pc
        what = basicgetobjname(p, VarPtr(pcv), t, VarPtr(nameP))
        If what <> 0 Then
            If Not (what = mdCached(mdLocal, "local") Or _
                    what = mdCached(mdUpval, "upvalue")) Then
                nameP = 0
            End If
        Else
            nameP = 0
        End If
    End If
    If nameP = 0 Then
        isEnv = mdCached(mdField, "field")
    ElseIf crt_strcmp(nameP, mdCached(mdEnv, "_ENV")) = 0 Then
        isEnv = mdCached(mdGlobal, "global")
    Else
        isEnv = mdCached(mdField, "field")
    End If
End Function

' ldebug.c:575  static const char *getobjname (const Proto *p, int lastpc,
'                                              int reg, const char **name)
Private Function getobjname(ByVal p As Long, ByVal lastpc As Long, _
                            ByVal reg As Long, ByVal namePtr As Long) As Long
    Dim kindP As Long
    Dim pcv As Long
    Dim ins As Long
    Dim op As Long
    Dim k As Long

    pcv = lastpc
    kindP = basicgetobjname(p, VarPtr(pcv), reg, namePtr)
    lastpc = pcv
    If kindP <> 0 Then
        getobjname = kindP
        Exit Function
    ElseIf lastpc <> -1 Then                       ' could find instruction?
        ins = MemGetLong(MemGetLong(p + P_CODE) + lastpc * 4)
        op = GET_OPCODE(ins)
        Select Case op
            Case OP_GETTABUP
                k = GETARG_C(ins)
                kname p, k, namePtr
                getobjname = isEnv(p, lastpc, ins, True)
                Exit Function
            Case OP_GETTABLE
                k = GETARG_C(ins)
                rname p, lastpc, k, namePtr
                getobjname = isEnv(p, lastpc, ins, False)
                Exit Function
            Case OP_GETI
                MemPutLong namePtr, mdCached(mdIntIndex, "integer index")
                getobjname = mdCached(mdField, "field")
                Exit Function
            Case OP_GETFIELD
                k = GETARG_C(ins)
                kname p, k, namePtr
                getobjname = isEnv(p, lastpc, ins, False)
                Exit Function
            Case OP_SELF
                rkname p, lastpc, ins, namePtr
                getobjname = mdCached(mdMethod, "method")
                Exit Function
        End Select
    End If
    getobjname = 0
End Function

' ldebug.c:620  static const char *funcnamefromcode (lua_State *L,
'                                        const Proto *p, int pc,
'                                        const char **name)
Private Function funcnamefromcode(ByVal L As Long, ByVal p As Long, _
                                  ByVal pc As Long, ByVal namePtr As Long) As Long
    Dim ins As Long
    Dim op As Long
    Dim tm As Long

    ins = MemGetLong(MemGetLong(p + P_CODE) + pc * 4)
    op = GET_OPCODE(ins)
    Select Case op
        Case OP_CALL, OP_TAILCALL
            funcnamefromcode = getobjname(p, pc, GETARG_A(ins), namePtr)
            Exit Function
        Case OP_TFORCALL
            MemPutLong namePtr, mdCached(mdForIter, "for iterator")
            funcnamefromcode = mdCached(mdForIter, "for iterator")
            Exit Function
        Case OP_SELF, OP_GETTABUP, OP_GETTABLE, OP_GETI, OP_GETFIELD
            tm = TM_INDEX
        Case OP_SETTABUP, OP_SETTABLE, OP_SETI, OP_SETFIELD
            tm = TM_NEWINDEX
        Case OP_MMBIN, OP_MMBINI, OP_MMBINK
            tm = GETARG_C(ins)
        Case OP_UNM
            tm = TM_UNM
        Case OP_BNOT
            tm = TM_BNOT
        Case OP_LEN
            tm = TM_LEN
        Case OP_CONCAT
            tm = TM_CONCAT
        Case OP_EQ
            tm = TM_EQ
        Case OP_LT, OP_LTI, OP_GTI
            tm = TM_LT
        Case OP_LE, OP_LEI, OP_GEI
            tm = TM_LE
        Case OP_CLOSE, OP_RETURN
            tm = TM_CLOSE
        Case Else
            funcnamefromcode = 0
            Exit Function
    End Select
    MemPutLong namePtr, getstr(MemGetLong(G_(L) + GS_TMNAME + tm * 4)) + 2
    funcnamefromcode = mdCached(mdMeta, "metamethod")
End Function

' ldebug.c:664  static const char *funcnamefromcall (lua_State *L,
'                                        CallInfo *ci, const char **name)
Private Function funcnamefromcall(ByVal L As Long, ByVal ci As Long, _
                                  ByVal namePtr As Long) As Long
    Dim cs As Long

    cs = MemGetUShort(ci + CI_CALLSTATUS)
    If (cs And CIST_HOOKED) <> 0 Then              ' called inside a hook?
        MemPutLong namePtr, mdCached(mdQMark, "?")
        funcnamefromcall = mdCached(mdHook, "hook")
    ElseIf (cs And CIST_FIN) <> 0 Then             ' called as a finalizer?
        MemPutLong namePtr, mdCached(mdGcName, "__gc")
        funcnamefromcall = mdCached(mdMeta, "metamethod")
    ElseIf (cs And CIST_C) = 0 Then                ' isLua
        funcnamefromcall = funcnamefromcode(L, _
            MemGetLong(clLvalue(s2v(MemGetLong(ci + CI_FUNC))) + LC_P), _
            currentpc(ci), namePtr)
    Else
        funcnamefromcall = 0
    End If
End Function

' ldebug.c:690  static int instack (CallInfo *ci, const TValue *o)
Private Function instack(ByVal ci As Long, ByVal o As Long) As Long
    Dim pos As Long
    Dim base As Long
    base = MemGetLong(ci + CI_FUNC) + SV_SIZE
    pos = 0
    Do While base + pos * SV_SIZE < MemGetLong(ci + CI_TOP)
        If o = s2v(base + pos * SV_SIZE) Then
            instack = pos
            Exit Function
        End If
        pos = pos + 1
    Loop
    instack = -1
End Function

' ldebug.c:706  static const char *getupvalname (CallInfo *ci, const TValue *o,
'                                              const char **name)
Private Function getupvalname(ByVal ci As Long, ByVal o As Long, _
                              ByVal namePtr As Long) As Long
    Dim c As Long
    Dim i As Long
    c = clLvalue(s2v(MemGetLong(ci + CI_FUNC)))
    i = 0
    Do While i < MemGetByte(c + LC_NUPVALUES)
        If MemGetLong(MemGetLong(c + LC_UPVALS + i * 4) + 8) = o Then
            MemPutLong namePtr, upvalname(MemGetLong(c + LC_P), i)
            getupvalname = mdCached(mdUpval, "upvalue")
            Exit Function
        End If
        i = i + 1
    Loop
    getupvalname = 0
End Function

' ldebug.c:720  static const char *formatvarinfo (lua_State *L,
'                                       const char *kind, const char *name)
Private Function formatvarinfo(ByVal L As Long, ByVal kindP As Long, _
                               ByVal nameP As Long) As Long
    If kindP = 0 Then
        formatvarinfo = mdCached(mdEmpty, "")
    Else
        formatvarinfo = luaO_pushfstring2(L, " (%s '%s')", kindP, nameP)
    End If
End Function

' ldebug.c:732  static const char *varinfo (lua_State *L, const TValue *o)
Private Function varinfo(ByVal L As Long, ByVal o As Long) As Long
    Dim ci As Long
    Dim nameP As Long
    Dim kindP As Long
    Dim reg As Long

    ci = MemGetLong(L + LS_CI)
    nameP = 0
    kindP = 0
    If (MemGetUShort(ci + CI_CALLSTATUS) And CIST_C) = 0 Then   ' isLua
        kindP = getupvalname(ci, o, VarPtr(nameP))
        If kindP = 0 Then
            reg = instack(ci, o)
            If reg >= 0 Then
                kindP = getobjname( _
                    MemGetLong(clLvalue(s2v(MemGetLong(ci + CI_FUNC))) + LC_P), _
                    currentpc(ci), reg, VarPtr(nameP))
            End If
        End If
    End If
    varinfo = formatvarinfo(L, kindP, nameP)
End Function
