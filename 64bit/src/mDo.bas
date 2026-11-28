Attribute VB_Name = "mDo"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\ldo.c (1075 lines)
' Header : ldo.h
' Role   : Calls, stack growth, protected calls, error throw
' Status : COMPLETE (ldo.c 1:1; hooks wired into the VM)
'
' Function checklist (source line, C name):
'   [x]    91  luaD_seterrorobj
'   [x]   111  luaD_throw
'   [x]   135  luaD_rawrunprotected
'   [x]   162  relstack
'   [x]   179  correctstack
'   [x]   200  luaD_errerr
'   [x]   219  luaD_reallocstack
'   [x]   249  luaD_growstack
'   [x]   283  stackinuse
'   [x]   307  luaD_shrinkstack
'   [x]   322  luaD_inctop
'   [x]   335  luaD_hook
'   [x]   376  luaD_hookcall
'   [x]   394  rethook
'   [x]   419  tryfuncTM
'   [x]   440  moveresults
'   [x]   492  luaD_poscall
'   [x]   509  prepCallInfo
'   [x]   522  precallVB
'   [x]   546  precallC
'   [x]   572  luaD_pretailcall
'   [x]   625  luaD_precall
'   [x]   675  ccall
'   [x]   693  luaD_call
'   [x]   701  luaD_callnoyield
'   [x]   882  lua_resume
'   [x]   917  lua_isyieldable
'   [x]   922  lua_yieldk
'   [x]   975  luaD_closeprotected
'   [x]   997  luaD_pcall
'   [x]  1056  luaD_protectedparser
'
' The call sequence is complete: stack growth/reallocation, precall/poscall,
' tail calls, hooks (luaD_hook/luaD_hookcall/rethook), protected calls and
' coroutines are all translated. TestHooks exercises call/return/line/count and
' tail-call events; the coroutine tests exercise resume/yield.
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'===============================================================================
Option Explicit

' struct SParser layouts (ldo.c:1021)
Private Const SP_Z As Long = 0
Private Const SP_BUFF As Long = 4
Private Const SP_DYD As Long = 16
Private Const SP_MODE As Long = 52
Private Const SP_NAME As Long = 56
Private Const SP_SIZE As Long = 60

' Err.Raise numbers must not collide with VB6's own errors, so Lua statuses are
' shifted by LUA_THROW_BASE. luaD_rawrunprotected converts the number back to
' the exact Lua status stored in lua_longjmp.status.
Public Const LUA_THROW_BASE As Long = 2000

' Set when luaD_rawrunprotected catches a VB6 runtime error that was not raised
' by luaD_throw (i.e. a port-level failure such as an operation VB6 rejects but
' C accepts). luaD_seterrorobj turns it into a visible error object instead of
' letting the protected call look successful. Cleared when a protected call
' starts, consumed by luaD_seterrorobj.
Private mVBError As String

' ldo.c:196  #define ERRORSTACKSIZE (LUAI_MAXSTACK + 200)
Private Const ERRORSTACKSIZE As Long = 1000200

' #define yieldable(L) (((L)->nCcalls & 0xffff0000) == 0)
Private Function yieldable(ByVal L As Long) As Boolean
    yieldable = ((MemGetLong(L + LS_NCCALLS) And &HFFFF0000) = 0)
End Function

' ldo.c:91  void luaD_seterrorobj (lua_State *L, int errcode, StkId oldtop)
Public Sub luaD_seterrorobj(ByVal L As Long, ByVal errcode As Long, ByVal oldtop As Long)
    Dim g As Long
    Dim p As Long

    g = G_(L)
    Select Case errcode
        Case LUA_ERRMEM
            setsvalue2s L, oldtop, MemGetLong(g + GS_MEMERRMSG)
        Case LUA_OK
            setnilvalue oldtop
        Case LUA_ERRERR
            If Len(mVBError) > 0 Then
                p = AllocCStringBytes(mVBError)
                setsvalue2s L, oldtop, luaS_newlstr(L, p, Len(mVBError))
                MemFree p
                mVBError = ""
            Else
                p = AllocCStringA("error in error handling")
                setsvalue2s L, oldtop, luaS_newlstr(L, p, crt_strlen(p))
                MemFree p
            End If
        Case Else
            setobjs2s L, oldtop, MemGetLong(L + LS_TOP) - SV_SIZE
    End Select
    MemPutLong L + LS_TOP, oldtop + SV_SIZE
End Sub

' ldo.c:111  l_noret luaD_throw (lua_State *L, int errcode)
Public Sub luaD_throw(ByVal L As Long, ByVal errcode As Long)
    Dim lj As Long
    Dim g As Long
    Dim mainL As Long

    lj = MemGetLong(L + LS_ERRORJMP)
    If lj <> 0 Then                       ' thread has an error handler?
        MemPutLong lj + LJ_STATUS, errcode
        Err.Raise vbObjectError + LUA_THROW_BASE + errcode   ' LUAI_THROW
        Exit Sub
    End If

    ' Thread has no error handler: close upvalues, then re-throw in the main
    ' thread if it has a handler; otherwise abort (panic) as C does.
    g = G_(L)
    errcode = luaE_resetthread(L, errcode)
    MemPutByte L + LS_STATUS, errcode
    mainL = MemGetLong(g + GS_MAINTHREAD)
    If MemGetLong(mainL + LS_ERRORJMP) <> 0 Then
        setobjs2s L, MemGetLong(mainL + LS_TOP), MemGetLong(L + LS_TOP) - SV_SIZE
        MemPutLong mainL + LS_TOP, MemGetLong(mainL + LS_TOP) + SV_SIZE
        luaD_throw mainL, errcode
    Else
        If MemGetLong(g + GS_PANIC) <> 0 Then
            CallCFunction MemGetLong(g + GS_PANIC), L
        End If
        crt_abort
    End If
End Sub

' ldo.c:135  int luaD_rawrunprotected (lua_State *L, Pfunc f, void *ud)
' Emulates setjmp/longjmp with the VB6 error handler. The lua_longjmp node
' mirrors the C layout, so LJ_STATUS/LJ_PREVIOUS behave exactly as in the
' reference (see docs/ANALYSIS.md, D8).
Public Function luaD_rawrunprotected(ByVal L As Long, ByVal f As Long, ByVal ud As Long) As Long
    Dim lj As Long
    Dim previous As Long
    Dim oldnCcalls As Long
    Dim status As Long

    oldnCcalls = MemGetLong(L + LS_NCCALLS)
    lj = MemAlloc(LJ_SIZE)
    If lj = 0 Then
        luaD_rawrunprotected = LUA_ERRMEM
        Exit Function
    End If
    previous = MemGetLong(L + LS_ERRORJMP)
    MemPutLong lj + LJ_PREVIOUS, previous
    MemPutLong lj + LJ_STATUS, LUA_OK
    MemPutLong L + LS_ERRORJMP, lj

    On Error GoTo Caught
    CallPfunc f, L, ud               ' (*f)(L, ud)
    MemPutLong L + LS_ERRORJMP, previous
    MemPutLong L + LS_NCCALLS, oldnCcalls
    MemFree lj
    On Error GoTo 0
    luaD_rawrunprotected = LUA_OK
    Exit Function

Caught:
    status = MemGetLong(lj + LJ_STATUS)
    If status = LUA_OK Then
        ' No Lua error was thrown: a VB6 runtime error escaped from the ported
        ' C code. C would have produced an IEEE result or crashed; never report
        ' success, otherwise the script silently stops mid-chunk.
        status = LUA_ERRERR
        mVBError = "internal error: " & Err.Description
        Err.Clear
    End If
    MemPutLong L + LS_ERRORJMP, previous
    MemPutLong L + LS_NCCALLS, oldnCcalls
    On Error GoTo 0
    MemFree lj
    luaD_rawrunprotected = status
End Function

' ldo.c:200  l_noret luaD_errerr (lua_State *L)
Public Sub luaD_errerr(ByVal L As Long)
    Dim msg As Long
    msg = luaS_newliteral(L, "error in error handling")
    setsvalue2s L, MemGetLong(L + LS_TOP), msg
    MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) + SV_SIZE
    luaD_throw L, LUA_ERRERR
End Sub

' ldo.c:162  static void relstack (lua_State *L)
Private Sub relstack(ByVal L As Long)
    Dim cinfo As Long
    Dim uvp As Long
    Dim stkbase As Long

    stkbase = MemGetLong(L + LS_STACK)
    MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) - stkbase
    MemPutLong L + LS_TBCLIST, MemGetLong(L + LS_TBCLIST) - stkbase
    uvp = MemGetLong(L + LS_OPENUPVAL)
    Do While uvp <> 0
        MemPutLong uvp + UV_V, MemGetLong(uvp + UV_V) - stkbase
        uvp = MemGetLong(uvp + UV_OPEN_NEXT)
    Loop
    cinfo = MemGetLong(L + LS_CI)
    Do While cinfo <> 0
        MemPutLong cinfo + CI_TOP, MemGetLong(cinfo + CI_TOP) - stkbase
        MemPutLong cinfo + CI_FUNC, MemGetLong(cinfo + CI_FUNC) - stkbase
        cinfo = MemGetLong(cinfo + CI_PREVIOUS)
    Loop
End Sub

' ldo.c:179  static void correctstack (lua_State *L)
Private Sub correctstack(ByVal L As Long)
    Dim cinfo As Long
    Dim uvp As Long
    Dim stkbase As Long

    stkbase = MemGetLong(L + LS_STACK)
    MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) + stkbase
    MemPutLong L + LS_TBCLIST, MemGetLong(L + LS_TBCLIST) + stkbase
    uvp = MemGetLong(L + LS_OPENUPVAL)
    Do While uvp <> 0
        MemPutLong uvp + UV_V, s2v(MemGetLong(uvp + UV_V) + stkbase)
        uvp = MemGetLong(uvp + UV_OPEN_NEXT)
    Loop
    cinfo = MemGetLong(L + LS_CI)
    Do While cinfo <> 0
        MemPutLong cinfo + CI_TOP, MemGetLong(cinfo + CI_TOP) + stkbase
        MemPutLong cinfo + CI_FUNC, MemGetLong(cinfo + CI_FUNC) + stkbase
        If isLuaFrame(cinfo) Then MemPutByte cinfo + CI_U_L_TRAP, 1
        cinfo = MemGetLong(cinfo + CI_PREVIOUS)
    Loop
End Sub

' #define isLua(ci) (!((ci)->callstatus & CIST_C))
Private Function isLuaFrame(ByVal cinfo As Long) As Boolean
    isLuaFrame = ((MemGetUShort(cinfo + CI_CALLSTATUS) And CIST_C) = 0)
End Function

' #define stacksize(L) ((L)->stack_last.p - (L)->stack.p)  (element count)
Private Function stacksizeDo(ByVal L As Long) As Long
    stacksizeDo = (MemGetLong(L + LS_STACK_LAST) - MemGetLong(L + LS_STACK)) \ SV_SIZE
End Function

' ldo.c:219  int luaD_reallocstack (lua_State *L, int newsize, int raiseerror)
Public Function luaD_reallocstack(ByVal L As Long, ByVal newsize As Long, ByVal raiseerror As Long) As Boolean
    Dim oldsize As Long
    Dim i As Long
    Dim newstack As Long
    Dim oldgcstop As Long
    Dim g As Long

    g = G_(L)
    oldsize = stacksizeDo(L)
    oldgcstop = MemGetByte(g + GS_GCSTOPEM)
    relstack L
    MemPutByte g + GS_GCSTOPEM, 1
    newstack = luaM_reallocvector(L, MemGetLong(L + LS_STACK), _
                                  oldsize + EXTRA_STACK, newsize + EXTRA_STACK, SV_SIZE)
    MemPutByte g + GS_GCSTOPEM, oldgcstop
    If newstack = 0 Then
        correctstack L
        If raiseerror Then luaM_error L
        luaD_reallocstack = False
        Exit Function
    End If
    MemPutLong L + LS_STACK, newstack
    correctstack L
    MemPutLong L + LS_STACK_LAST, newstack + newsize * SV_SIZE
    For i = oldsize + EXTRA_STACK To newsize + EXTRA_STACK - 1
        setnilvalue newstack + i * SV_SIZE
    Next i
    luaD_reallocstack = True
End Function

' ldo.c:249  int luaD_growstack (lua_State *L, int n, int raiseerror)
Public Function luaD_growstack(ByVal L As Long, ByVal n As Long, ByVal raiseerror As Long) As Boolean
    Dim size As Long
    Dim newsize As Long
    Dim needed As Long

    size = stacksizeDo(L)
    If size > LUAI_MAXSTACK Then
        If raiseerror Then luaD_errerr L
        luaD_growstack = False
        Exit Function
    ElseIf n < LUAI_MAXSTACK Then
        newsize = 2 * size
        needed = ((MemGetLong(L + LS_TOP) - MemGetLong(L + LS_STACK)) \ SV_SIZE) + n
        If newsize > LUAI_MAXSTACK Then newsize = LUAI_MAXSTACK
        If newsize < needed Then newsize = needed
        If newsize <= LUAI_MAXSTACK Then
            luaD_growstack = luaD_reallocstack(L, newsize, raiseerror)
            Exit Function
        End If
    End If
    Call luaD_reallocstack(L, ERRORSTACKSIZE, raiseerror)
    If raiseerror Then luaG_runerror L, "stack overflow"
    luaD_growstack = False
End Function

' ldo.c:283  static int stackinuse (lua_State *L)
Private Function stackinuse(ByVal L As Long) As Long
    Dim cinfo As Long
    Dim res As Long
    Dim lim As Long

    lim = MemGetLong(L + LS_TOP)
    cinfo = MemGetLong(L + LS_CI)
    Do While cinfo <> 0
        If lim < MemGetLong(cinfo + CI_TOP) Then lim = MemGetLong(cinfo + CI_TOP)
        cinfo = MemGetLong(cinfo + CI_PREVIOUS)
    Loop
    res = ((lim - MemGetLong(L + LS_STACK)) \ SV_SIZE) + 1
    If res < LUA_MINSTACK Then res = LUA_MINSTACK
    stackinuse = res
End Function

' ldo.c:307  void luaD_shrinkstack (lua_State *L)
Public Sub luaD_shrinkstack(ByVal L As Long)
    Dim inuse As Long
    Dim mx As Long
    Dim nsize As Long

    inuse = stackinuse(L)
    If inuse > LUAI_MAXSTACK \ 3 Then mx = LUAI_MAXSTACK Else mx = inuse * 3
    If inuse <= LUAI_MAXSTACK And stacksizeDo(L) > mx Then
        If inuse > LUAI_MAXSTACK \ 2 Then nsize = LUAI_MAXSTACK Else nsize = inuse * 2
        Call luaD_reallocstack(L, nsize, 0)
    End If
    luaE_shrinkCI L
End Sub

' ldo.c:322  void luaD_inctop (lua_State *L)
Public Sub luaD_inctop(ByVal L As Long)
    If (MemGetLong(L + LS_STACK_LAST) - MemGetLong(L + LS_TOP)) <= SV_SIZE Then
        Call luaD_growstack(L, 1, 1)
    End If
    MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) + SV_SIZE
End Sub

' ldo.c:335  void luaD_hook (lua_State *L, int event, int line,
'                               int ftransfer, int ntransfer)
Public Sub luaD_hook(ByVal L As Long, ByVal hookEvent As Long, ByVal line As Long, _
                     ByVal ftransfer As Long, ByVal ntransfer As Long)
    Dim hook As Long
    Dim mask As Long
    Dim ci As Long
    Dim top As Long
    Dim ciTop As Long
    Dim ar As Long

    hook = MemGetLong(L + LS_HOOK)
    If hook = 0 Or MemGetByte(L + LS_ALLOWHOOK) = 0 Then Exit Sub
    mask = CIST_HOOKED
    ci = MemGetLong(L + LS_CI)
    top = savestack(L, MemGetLong(L + LS_TOP))       ' preserve original top
    ciTop = savestack(L, MemGetLong(ci + CI_TOP))    ' idem for ci.top
    ar = MemAllocZero(DB_SIZE)
    MemPutLong ar + DB_EVENT, hookEvent
    MemPutLong ar + DB_CURRENTLINE, line
    MemPutLong ar + DB_I_CI, ci
    If ntransfer <> 0 Then
        mask = mask Or CIST_TRAN                     ' ci has transfer info
        MemPutShort ci + CI_U2_FTRANSFER, ftransfer
        MemPutShort ci + CI_U2_NTRANSFER, ntransfer
    End If
    If isLuaFrame(ci) And MemGetLong(L + LS_TOP) < MemGetLong(ci + CI_TOP) Then
        MemPutLong L + LS_TOP, MemGetLong(ci + CI_TOP)  ' protect whole activation
    End If
    Call luaD_checkstack(L, LUA_MINSTACK)
    If MemGetLong(ci + CI_TOP) < MemGetLong(L + LS_TOP) + LUA_MINSTACK * SV_SIZE Then
        MemPutLong ci + CI_TOP, MemGetLong(L + LS_TOP) + LUA_MINSTACK * SV_SIZE
    End If
    MemPutByte L + LS_ALLOWHOOK, 0                   ' no hooks inside a hook
    MemPutUShort ci + CI_CALLSTATUS, MemGetUShort(ci + CI_CALLSTATUS) Or mask
    Call CallHook(hook, L, ar)
    MemPutByte L + LS_ALLOWHOOK, 1
    MemPutLong ci + CI_TOP, MemGetLong(L + LS_STACK) + ciTop
    MemPutLong L + LS_TOP, MemGetLong(L + LS_STACK) + top
    MemPutUShort ci + CI_CALLSTATUS, MemGetUShort(ci + CI_CALLSTATUS) And Not mask
    MemFree ar
End Sub

' ldo.c:376  void luaD_hookcall (lua_State *L, CallInfo *ci)
Public Sub luaD_hookcall(ByVal L As Long, ByVal ci As Long)
    Dim hookEvent As Long
    Dim p As Long

    MemPutLong L + LS_OLDPC, 0                       ' set oldpc for new function
    If (MemGetByte(L + LS_HOOKMASK) And LUA_MASKCALL) <> 0 Then
        If (MemGetUShort(ci + CI_CALLSTATUS) And CIST_TAIL) <> 0 Then
            hookEvent = LUA_HOOKTAILCALL
        Else
            hookEvent = LUA_HOOKCALL
        End If
        p = MemGetLong(clLvalue(s2v(MemGetLong(ci + CI_FUNC))) + LC_P)
        MemPutLong ci + CI_U_L_SAVEDPC, MemGetLong(ci + CI_U_L_SAVEDPC) + 4
        Call luaD_hook(L, hookEvent, -1, 1, MemGetByte(p + P_NUMPARAMS))
        MemPutLong ci + CI_U_L_SAVEDPC, MemGetLong(ci + CI_U_L_SAVEDPC) - 4
    End If
End Sub

' ldo.c:394  static void rethook (lua_State *L, CallInfo *ci, int nres)
Private Sub rethook(ByVal L As Long, ByVal ci As Long, ByVal nres As Long)
    Dim firstres As Long
    Dim delta As Long
    Dim ftransfer As Long
    Dim p As Long

    If (MemGetByte(L + LS_HOOKMASK) And LUA_MASKRET) <> 0 Then
        firstres = MemGetLong(L + LS_TOP) - nres * SV_SIZE
        delta = 0
        If isLuaFrame(ci) Then
            p = MemGetLong(clLvalue(s2v(MemGetLong(ci + CI_FUNC))) + LC_P)
            If MemGetByte(p + P_IS_VARARG) <> 0 Then
                delta = MemGetLong(ci + CI_U_L_NEXTRARGS) + MemGetByte(p + P_NUMPARAMS) + 1
            End If
        End If
        MemPutLong ci + CI_FUNC, MemGetLong(ci + CI_FUNC) + delta * SV_SIZE
        ftransfer = (firstres - MemGetLong(ci + CI_FUNC)) \ SV_SIZE
        Call luaD_hook(L, LUA_HOOKRET, -1, ftransfer, nres)
        MemPutLong ci + CI_FUNC, MemGetLong(ci + CI_FUNC) - delta * SV_SIZE
    End If
    ci = MemGetLong(ci + CI_PREVIOUS)
    If ci <> 0 Then
        If isLuaFrame(ci) Then
            p = MemGetLong(clLvalue(s2v(MemGetLong(ci + CI_FUNC))) + LC_P)
            MemPutLong L + LS_OLDPC, _
                       (MemGetLong(ci + CI_U_L_SAVEDPC) - MemGetLong(p + P_CODE)) \ 4 - 1
        End If
    End If
End Sub

'--- call sequence -------------------------------------------------------------

' #define savestack(L,pt) (cast_charp(pt) - cast_charp(L->stack.p))
Private Function savestack(ByVal L As Long, ByVal p As Long) As Long
    savestack = p - MemGetLong(L + LS_STACK)
End Function

' Macro luaD_checkstackaux / checkstackGCp, preserving 'p' across a grow.
Public Sub luaD_checkstack(ByVal L As Long, ByVal n As Long)
    If (MemGetLong(L + LS_STACK_LAST) - MemGetLong(L + LS_TOP)) <= n * SV_SIZE Then
        Call luaD_growstack(L, n, 1)
    End If
End Sub

' #define isLuacode(ci) (!((ci)->callstatus & (CIST_C | CIST_HOOKED)))
Public Function isLuacode(ByVal cinfo As Long) As Boolean
    isLuacode = ((MemGetUShort(cinfo + CI_CALLSTATUS) And (CIST_C Or CIST_HOOKED)) = 0)
End Function

Public Sub CheckStackGCp(ByVal L As Long, ByVal n As Long, ByRef p As Long)
    Dim off As Long
    If (MemGetLong(L + LS_STACK_LAST) - MemGetLong(L + LS_TOP)) <= n * SV_SIZE Then
        off = savestack(L, p)
        luaC_checkGC L
        Call luaD_growstack(L, n, 1)
        p = MemGetLong(L + LS_STACK) + off
    End If
End Sub

' #define getCcalls(L) ((L)->nCcalls & 0xffff)
Private Function getCcallsDo(ByVal L As Long) As Long
    getCcallsDo = MemGetLong(L + LS_NCCALLS) And &HFFFF&
End Function

' #define hastocloseCfunc(n) ((n) < LUA_MULTRET)
Private Function hastocloseCfunc(ByVal n As Long) As Boolean
    hastocloseCfunc = (n < LUA_MULTRET)
End Function

' #define decodeNresults(n) (-(n) - 3)
Private Function decodeNresults(ByVal n As Long) As Long
    decodeNresults = -n - 3
End Function

' ldo.c:419  static StkId tryfuncTM (lua_State *L, StkId func)
Private Function tryfuncTM(ByVal L As Long, ByVal func As Long) As Long
    Dim tm As Long
    Dim p As Long

    CheckStackGCp L, 1, func
    tm = luaT_gettmbyobj(L, s2v(func), TM_CALL)
    If ttisnil(tm) Then luaG_callerror L, s2v(func)
    p = MemGetLong(L + LS_TOP)
    Do While p > func
        setobjs2s L, p, p - SV_SIZE
        p = p - SV_SIZE
    Loop
    MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) + SV_SIZE
    setobj2s L, func, tm
    tryfuncTM = func
End Function

' ldo.c:440  l_sinline void moveresults (lua_State *L, StkId res, int nres,
'                                           int wanted)
Private Sub moveresults(ByVal L As Long, ByRef res As Long, ByVal nres As Long, ByVal wanted As Long)
    Dim firstresult As Long
    Dim i As Long
    Dim w As Long
    Dim cinfo As Long
    Dim savedres As Long

    w = wanted
    Select Case w
        Case 0
            MemPutLong L + LS_TOP, res
            Exit Sub
        Case 1
            If nres = 0 Then
                setnilvalue res
            Else
                setobjs2s L, res, MemGetLong(L + LS_TOP) - nres * SV_SIZE
            End If
            MemPutLong L + LS_TOP, res + SV_SIZE
            Exit Sub
        Case LUA_MULTRET
            w = nres
        Case Else
            If hastocloseCfunc(w) Then
                cinfo = MemGetLong(L + LS_CI)
                MemPutShort cinfo + CI_CALLSTATUS, MemGetUShort(cinfo + CI_CALLSTATUS) Or CIST_CLSRET
                MemPutShort cinfo + CI_U2_NRES, nres
                res = luaF_close(L, res, CLOSEKTOP, 1)
                MemPutShort cinfo + CI_CALLSTATUS, MemGetUShort(cinfo + CI_CALLSTATUS) And Not CIST_CLSRET
                If MemGetByte(L + LS_HOOKMASK) <> 0 Then   ' hook after __close's
                    savedres = savestack(L, res)
                    rethook L, cinfo, nres
                    res = MemGetLong(L + LS_STACK) + savedres
                End If
                w = decodeNresults(w)
                If w = LUA_MULTRET Then w = nres
            End If
    End Select

    firstresult = MemGetLong(L + LS_TOP) - nres * SV_SIZE
    If nres > w Then nres = w
    For i = 0 To nres - 1
        setobjs2s L, res + i * SV_SIZE, firstresult + i * SV_SIZE
    Next i
    Do While i < w
        setnilvalue res + i * SV_SIZE
        i = i + 1
    Loop
    MemPutLong L + LS_TOP, res + w * SV_SIZE
End Sub

' ldo.c:492  void luaD_poscall (lua_State *L, CallInfo *ci, int nres)
Public Sub luaD_poscall(ByVal L As Long, ByVal ci As Long, ByVal nres As Long)
    Dim wanted As Long
    Dim res As Long

    wanted = MemGetShort(ci + CI_NRESULTS)
    If (MemGetByte(L + LS_HOOKMASK) <> 0) And Not hastocloseCfunc(wanted) Then
        rethook L, ci, nres
    End If
    res = MemGetLong(ci + CI_FUNC)
    Call moveresults(L, res, nres, wanted)
    MemPutLong L + LS_CI, MemGetLong(ci + CI_PREVIOUS)
End Sub

' #define next_ci(L) (L->ci->next ? L->ci->next : luaE_extendCI(L))
Private Function nextCallInfo(ByVal L As Long) As Long
    Dim nxt As Long
    nxt = MemGetLong(MemGetLong(L + LS_CI) + CI_NEXT)
    If nxt <> 0 Then
        nextCallInfo = nxt
    Else
        nextCallInfo = luaE_extendCI(L)
    End If
End Function

' ldo.c:509  l_sinline CallInfo *prepCallInfo (lua_State *L, StkId func,
'                                              int nret, int mask, StkId top)
Private Function prepareCallInfo(ByVal L As Long, ByVal func As Long, ByVal nret As Long, _
                                 ByVal cmask As Long, ByVal newtop As Long) As Long
    Dim newci As Long
    newci = nextCallInfo(L)
    MemPutLong L + LS_CI, newci
    MemPutLong newci + CI_FUNC, func
    MemPutShort newci + CI_NRESULTS, nret
    MemPutShort newci + CI_CALLSTATUS, cmask
    MemPutLong newci + CI_TOP, newtop
    prepareCallInfo = newci
End Function

' ldo.c:522/546  precallVB / precallC
Public Function precallVB(ByVal L As Long, ByVal func As Long, ByVal nresults As Long, ByVal f As Long) As Long
    Dim n As Long
    Dim cinfo As Long

    CheckStackGCp L, LUA_MINSTACK, func
    cinfo = prepareCallInfo(L, func, nresults, CIST_C, MemGetLong(L + LS_TOP) + LUA_MINSTACK * SV_SIZE)
    If (MemGetByte(L + LS_HOOKMASK) And LUA_MASKCALL) <> 0 Then
        Call luaD_hook(L, LUA_HOOKCALL, -1, 1, _
                       ((MemGetLong(L + LS_TOP) - func) \ SV_SIZE) - 1)
    End If
    n = CallCFunction(f, L)
    Call luaD_poscall(L, cinfo, n)
    precallVB = n
End Function

Public Function precallC(ByVal L As Long, ByVal func As Long, ByVal nresults As Long, ByVal f As Long) As Long
    Dim n As Long
    Dim cinfo As Long

    CheckStackGCp L, LUA_MINSTACK, func
    cinfo = prepareCallInfo(L, func, nresults, CIST_C, MemGetLong(L + LS_TOP) + LUA_MINSTACK * SV_SIZE)
    If (MemGetByte(L + LS_HOOKMASK) And LUA_MASKCALL) <> 0 Then
        Call luaD_hook(L, LUA_HOOKCALL, -1, 1, _
                       ((MemGetLong(L + LS_TOP) - func) \ SV_SIZE) - 1)
    End If
    n = CallCFunction(f, L)
    Call luaD_poscall(L, cinfo, n)
    precallC = n
End Function

' ldo.c:625  CallInfo *luaD_precall (lua_State *L, StkId func, int nresults)
Public Function luaD_precall(ByVal L As Long, ByVal func As Long, ByVal nresults As Long) As Long
    Dim p As Long
    Dim narg As Long
    Dim nfixparams As Long
    Dim fsize As Long
    Dim cinfo As Long

    Do
        Select Case ttypetag(s2v(func))
            Case LUA_VCCL
                Call precallC(L, func, nresults, MemGetLong(clCvalue(s2v(func)) + CC_F))
                luaD_precall = 0
                Exit Function
            Case LUA_VLVBF
                Call precallVB(L, func, nresults, fvalue(s2v(func)))
                luaD_precall = 0
                Exit Function
            Case LUA_VLCF
                Call precallC(L, func, nresults, fvalue(s2v(func)))
                luaD_precall = 0
                Exit Function
            Case LUA_VLCL
                p = MemGetLong(clLvalue(s2v(func)) + LC_P)
                narg = ((MemGetLong(L + LS_TOP) - func) \ SV_SIZE) - 1
                nfixparams = MemGetByte(p + P_NUMPARAMS)
                fsize = MemGetByte(p + P_MAXSTACKSIZE)
                CheckStackGCp L, fsize, func
                cinfo = prepareCallInfo(L, func, nresults, 0, func + (1 + fsize) * SV_SIZE)
                MemPutLong cinfo + CI_U_L_SAVEDPC, MemGetLong(p + P_CODE)
                Do While narg < nfixparams
                    setnilvalue MemGetLong(L + LS_TOP)
                    MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) + SV_SIZE
                    narg = narg + 1
                Loop
                luaD_precall = cinfo
                Exit Function
            Case Else
                func = tryfuncTM(L, func)
        End Select
    Loop
End Function

' ldo.c:572  int luaD_pretailcall (lua_State *L, CallInfo *ci, StkId func,
'                                     int narg1, int delta)
Public Function luaD_pretailcall(ByVal L As Long, ByVal ci As Long, ByVal func As Long, _
                                 ByVal narg1 As Long, ByVal delta As Long) As Long
    Dim p As Long
    Dim fsize As Long
    Dim nfixparams As Long
    Dim i As Long
    Dim f As Long

    Do
        Select Case ttypetag(s2v(func))
            Case LUA_VCCL
                luaD_pretailcall = precallC(L, func, LUA_MULTRET, _
                                            MemGetLong(clCvalue(s2v(func)) + CC_F))
                Exit Function
            Case LUA_VLVBF
                luaD_pretailcall = precallVB(L, func, LUA_MULTRET, fvalue(s2v(func)))
                Exit Function
            Case LUA_VLCF
                luaD_pretailcall = precallC(L, func, LUA_MULTRET, fvalue(s2v(func)))
                Exit Function
            Case LUA_VLCL
                p = MemGetLong(clLvalue(s2v(func)) + LC_P)
                fsize = MemGetByte(p + P_MAXSTACKSIZE)
                nfixparams = MemGetByte(p + P_NUMPARAMS)
                CheckStackGCp L, fsize - delta, func
                f = MemGetLong(ci + CI_FUNC) - delta * SV_SIZE
                MemPutLong ci + CI_FUNC, f
                For i = 0 To narg1 - 1
                    setobjs2s L, f + i * SV_SIZE, func + i * SV_SIZE
                Next i
                func = f
                Do While narg1 <= nfixparams
                    setnilvalue s2v(func + narg1 * SV_SIZE)
                    narg1 = narg1 + 1
                Loop
                MemPutLong ci + CI_TOP, func + (1 + fsize) * SV_SIZE
                MemPutLong ci + CI_U_L_SAVEDPC, MemGetLong(p + P_CODE)
                MemPutUShort ci + CI_CALLSTATUS, _
                           MemGetUShort(ci + CI_CALLSTATUS) Or CIST_TAIL
                MemPutLong L + LS_TOP, func + narg1 * SV_SIZE
                luaD_pretailcall = -1
                Exit Function
            Case Else
                func = tryfuncTM(L, func)
                narg1 = narg1 + 1
        End Select
    Loop
End Function
Private Sub ccall(ByVal L As Long, ByVal func As Long, ByVal nResults As Long, ByVal inc As Long)
    Dim cinfo As Long

    MemPutLong L + LS_NCCALLS, MemGetLong(L + LS_NCCALLS) + inc
    If getCcallsDo(L) >= LUAI_MAXCCALLS Then
        CheckStackGCp L, 0, func
        luaE_checkcstack L
    End If
    cinfo = luaD_precall(L, func, nResults)
    If cinfo <> 0 Then
        MemPutShort cinfo + CI_CALLSTATUS, CIST_FRESH
        luaV_execute L, cinfo
    End If
    MemPutLong L + LS_NCCALLS, MemGetLong(L + LS_NCCALLS) - inc
End Sub

' ldo.c:693  void luaD_call (lua_State *L, StkId func, int nResults)
Public Sub luaD_call(ByVal L As Long, ByVal func As Long, ByVal nResults As Long)
    Call ccall(L, func, nResults, 1)
End Sub

' ldo.c:701  void luaD_callnoyield (lua_State *L, StkId func, int nResults)
Public Sub luaD_callnoyield(ByVal L As Long, ByVal func As Long, ByVal nResults As Long)
    Call ccall(L, func, nResults, &H10001)
End Sub

' ldo.c:997  int luaD_pcall (lua_State *L, Pfunc func, void *u,
'                            ptrdiff_t old_top, ptrdiff_t ef)
Public Function luaD_pcall(ByVal L As Long, ByVal pfunc As Long, ByVal u As Long, _
                           ByVal old_top As Long, ByVal ef As Long) As Long
    Dim status As Long
    Dim old_ci As Long
    Dim old_allowhooks As Long
    Dim old_errfunc As Long

    old_ci = MemGetLong(L + LS_CI)
    old_allowhooks = MemGetByte(L + LS_ALLOWHOOK)
    old_errfunc = MemGetLong(L + LS_ERRFUNC)
    MemPutLong L + LS_ERRFUNC, ef
    mVBError = ""
    status = luaD_rawrunprotected(L, pfunc, u)
    If status <> LUA_OK Then
        MemPutLong L + LS_CI, old_ci
        MemPutByte L + LS_ALLOWHOOK, old_allowhooks
        status = luaD_closeprotected(L, old_top, status)
        luaD_seterrorobj L, status, MemGetLong(L + LS_STACK) + old_top
        luaD_shrinkstack L
    End If
    MemPutLong L + LS_ERRFUNC, old_errfunc
    luaD_pcall = status
End Function

' ldo.c:965  static void closepaux (lua_State *L, void *ud)
Private Sub closepaux(ByVal L As Long, ByVal ud As Long)
    luaF_close L, MemGetLong(ud), MemGetLong(ud + 4), 0
End Sub

' ldo.c:975  int luaD_closeprotected (lua_State *L, ptrdiff_t level, int status)
Public Function luaD_closeprotected(ByVal L As Long, ByVal level As Long, ByVal status As Long) As Long
    Dim old_ci As Long
    Dim old_allowhooks As Long
    Dim pcl As Long

    old_ci = MemGetLong(L + LS_CI)
    old_allowhooks = MemGetByte(L + LS_ALLOWHOOK)
    pcl = MemAlloc(8)
    If pcl = 0 Then
        luaD_closeprotected = LUA_ERRMEM
        Exit Function
    End If
    Do
        MemPutLong pcl, MemGetLong(L + LS_STACK) + level
        MemPutLong pcl + 4, status
        status = luaD_rawrunprotected(L, FnPtr(AddressOf closepaux), pcl)
        If status = LUA_OK Then
            luaD_closeprotected = MemGetLong(pcl + 4)
            MemFree pcl
            Exit Function
        Else
            MemPutLong L + LS_CI, old_ci
            MemPutByte L + LS_ALLOWHOOK, old_allowhooks
        End If
    Loop
End Function

' ldo.c:917  int lua_isyieldable (lua_State *L)
Public Function lua_isyieldable(ByVal L As Long) As Long
    If yieldable(L) Then lua_isyieldable = 1 Else lua_isyieldable = 0
End Function

'--- coroutine continuations -----------------------------------------------------

' #define getcistrecst(ci) (((ci)->callstatus >> CIST_RECST) & 7)
Private Function getcistrecst(ByVal ci As Long) As Long
    getcistrecst = U32Shr(MemGetUShort(ci + CI_CALLSTATUS), CIST_RECST) And 7
End Function

' #define setcistrecst(ci,st) (callstatus = (callstatus & ~(7 << CIST_RECST)) |
'                                  (st << CIST_RECST))
Private Sub setcistrecst(ByVal ci As Long, ByVal st As Long)
    Dim cs As Long
    cs = MemGetUShort(ci + CI_CALLSTATUS)
    cs = cs And Not U32Shl(7, CIST_RECST)
    cs = cs Or U32Shl(st And 7, CIST_RECST)
    MemPutUShort ci + CI_CALLSTATUS, cs
End Sub

' #define errorstatus(s) ((s) > LUA_YIELD)
Private Function errorstatus(ByVal status As Long) As Boolean
    errorstatus = (status > LUA_YIELD)
End Function

' ldo.c:722  static int finishpcallk (lua_State *L, CallInfo *ci)
Private Function finishpcallk(ByVal L As Long, ByVal ci As Long) As Long
    Dim status As Long
    Dim func As Long
    Dim cs As Long

    status = getcistrecst(ci)
    If status = LUA_OK Then                        ' no error?
        status = LUA_YIELD                         ' interrupted by a yield
    Else                                           ' error
        func = MemGetLong(L + LS_STACK) + MemGetLong(ci + CI_U2_FUNCIDX)
        cs = MemGetUShort(ci + CI_CALLSTATUS)
        MemPutByte L + LS_ALLOWHOOK, cs And CIST_OAH
        func = luaF_close(L, func, status, 1)      ' can yield or raise
        luaD_seterrorobj L, status, func
        luaD_shrinkstack L
        setcistrecst ci, LUA_OK
    End If
    cs = MemGetUShort(ci + CI_CALLSTATUS)
    cs = cs And Not CIST_YPCALL
    MemPutUShort ci + CI_CALLSTATUS, cs
    MemPutLong L + LS_ERRFUNC, MemGetLong(ci + CI_U_C_OLD_ERRFUNC)
    finishpcallk = status
End Function

' ldo.c:755  static void finishCcall (lua_State *L, CallInfo *ci)
Private Sub finishCcall(ByVal L As Long, ByVal ci As Long)
    Dim n As Long
    Dim cs As Long
    Dim status As Long

    cs = MemGetUShort(ci + CI_CALLSTATUS)
    If (cs And CIST_CLSRET) <> 0 Then              ' was returning?
        n = MemGetShort(ci + CI_U2_NRES)           ' redo luaD_poscall
    Else
        status = LUA_YIELD
        If (cs And CIST_YPCALL) <> 0 Then status = finishpcallk(L, ci)
        ' adjustresults(L, LUA_MULTRET)
        cs = MemGetLong(L + LS_CI)
        If MemGetLong(cs + CI_TOP) < MemGetLong(L + LS_TOP) Then
            MemPutLong cs + CI_TOP, MemGetLong(L + LS_TOP)
        End If
        n = CallKFunction(MemGetLong(ci + CI_U_C_K), L, status, _
                          MemGetLong(ci + CI_U_C_CTX))
    End If
    luaD_poscall L, ci, n
End Sub

' ldo.c:783  static void unroll (lua_State *L, void *ud)
Private Sub unroll(ByVal L As Long)
    Dim ci As Long
    Do
        ci = MemGetLong(L + LS_CI)
        If ci = L + LS_BASE_CI Then Exit Do        ' empty stack
        If Not isLuaFrame(ci) Then                 ' C function?
            finishCcall L, ci
        Else                                       ' Lua function
            luaV_finishOp L
            luaV_execute L, ci
        End If
    Loop
End Sub

Private Sub unrollPfunc(ByVal L As Long, ByVal ud As Long)
    unroll L
End Sub

' ldo.c:801  static CallInfo *findpcall (lua_State *L)
Private Function findpcall(ByVal L As Long) As Long
    Dim ci As Long
    ci = MemGetLong(L + LS_CI)
    Do While ci <> 0
        If (MemGetUShort(ci + CI_CALLSTATUS) And CIST_YPCALL) <> 0 Then
            findpcall = ci
            Exit Function
        End If
        ci = MemGetLong(ci + CI_PREVIOUS)
    Loop
    findpcall = 0
End Function

' ldo.c:816  static int resume_error (lua_State *L, const char *msg, int narg)
Private Function resume_error(ByVal L As Long, ByVal msg As String, _
                              ByVal narg As Long) As Long
    Dim p As Long
    MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) - narg * SV_SIZE
    p = AllocCStringA(msg)
    setsvalue2s L, MemGetLong(L + LS_TOP), luaS_newlstr(L, p, Len(msg))
    MemFree p
    MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) + SV_SIZE
    resume_error = LUA_ERRRUN
End Function

' ldo.c:832  static void resume (lua_State *L, void *ud)
' (named coResume because VB6 reserves 'Resume')
Private Sub coResume(ByVal L As Long, ByVal ud As Long)
    Dim n As Long
    Dim firstArg As Long
    Dim ci As Long

    n = MemGetLong(ud)                             ' number of arguments
    firstArg = MemGetLong(L + LS_TOP) - n * SV_SIZE
    ci = MemGetLong(L + LS_CI)
    If MemGetByte(L + LS_STATUS) = LUA_OK Then     ' starting a coroutine?
        ccall L, firstArg - SV_SIZE, LUA_MULTRET, 0
    Else                                           ' resuming from a yield
        MemPutByte L + LS_STATUS, LUA_OK
        If isLuaFrame(ci) Then                     ' yielded inside a hook?
            MemPutLong ci + CI_U_L_SAVEDPC, MemGetLong(ci + CI_U_L_SAVEDPC) - 4
            MemPutLong L + LS_TOP, firstArg         ' discard arguments
            luaV_execute L, ci
        Else                                       ' 'common' yield
            If MemGetLong(ci + CI_U_C_K) <> 0 Then
                n = CallKFunction(MemGetLong(ci + CI_U_C_K), L, LUA_YIELD, _
                                  MemGetLong(ci + CI_U_C_CTX))
            End If
            luaD_poscall L, ci, n
        End If
        unroll L
    End If
End Sub

Private Sub resumePfunc(ByVal L As Long, ByVal ud As Long)
    coResume L, ud
End Sub

' ldo.c:871  static int precover (lua_State *L, int status)
Private Function precover(ByVal L As Long, ByVal status As Long) As Long
    Dim ci As Long
    Do While errorstatus(status)
        ci = findpcall(L)
        If ci = 0 Then Exit Do
        MemPutLong L + LS_CI, ci                  ' go down to recovery
        setcistrecst ci, status
        status = luaD_rawrunprotected(L, FnPtr(AddressOf unrollPfunc), 0)
    Loop
    precover = status
End Function

' ldo.c:882  LUA_API int lua_resume (lua_State *L, lua_State *from, int nargs,
'                                        int *nresults)
Public Function lua_resume(ByVal L As Long, ByVal from As Long, ByVal nargs As Long, _
                           ByVal nresultsPtr As Long) As Long
    Dim status As Long
    Dim ud As Long
    Dim top As Long

    If MemGetByte(L + LS_STATUS) = LUA_OK Then     ' may be starting a coroutine
        If MemGetLong(L + LS_CI) <> L + LS_BASE_CI Then
            lua_resume = resume_error(L, "cannot resume non-suspended coroutine", nargs)
            Exit Function
        ElseIf (MemGetLong(L + LS_TOP) - _
                (MemGetLong(MemGetLong(L + LS_CI) + CI_FUNC) + SV_SIZE)) \ SV_SIZE = nargs Then
            lua_resume = resume_error(L, "cannot resume dead coroutine", nargs)
            Exit Function
        End If
    ElseIf MemGetByte(L + LS_STATUS) <> LUA_YIELD Then
        lua_resume = resume_error(L, "cannot resume dead coroutine", nargs)
        Exit Function
    End If
    If from <> 0 Then
        MemPutLong L + LS_NCCALLS, getCcallsDo(from)   ' masked C-call count
    Else
        MemPutLong L + LS_NCCALLS, 0
    End If
    If getCcallsDo(L) >= LUAI_MAXCCALLS Then
        lua_resume = resume_error(L, "C stack overflow", nargs)
        Exit Function
    End If
    MemPutLong L + LS_NCCALLS, MemGetLong(L + LS_NCCALLS) + 1

    ud = MemAlloc(4)
    If ud = 0 Then
        lua_resume = LUA_ERRMEM
        Exit Function
    End If
    MemPutLong ud, nargs
    status = luaD_rawrunprotected(L, FnPtr(AddressOf resumePfunc), ud)
    MemFree ud
    status = precover(L, status)                   ' recover from protected errors
    If errorstatus(status) Then                    ' unrecoverable error
        MemPutByte L + LS_STATUS, status
        luaD_seterrorobj L, status, MemGetLong(L + LS_TOP)
        MemPutLong MemGetLong(L + LS_CI) + CI_TOP, MemGetLong(L + LS_TOP)
    End If
    If nresultsPtr <> 0 Then
        If status = LUA_YIELD Then
            MemPutLong nresultsPtr, MemGetShort(MemGetLong(L + LS_CI) + CI_U2_NYIELD)
        Else
            top = MemGetLong(L + LS_TOP)
            MemPutLong nresultsPtr, (top - _
                (MemGetLong(MemGetLong(L + LS_CI) + CI_FUNC) + SV_SIZE)) \ SV_SIZE
        End If
    End If
    lua_resume = status
End Function

' ldo.c:922  LUA_API int lua_yieldk (lua_State *L, int nresults, lua_KContext ctx,
'                                     lua_KFunction k)
Public Function lua_yieldk(ByVal L As Long, ByVal nresults As Long, ByVal ctx As Long, _
                           ByVal k As Long) As Long
    Dim ci As Long
    Dim mainL As Long

    If Not yieldable(L) Then
        mainL = MemGetLong(G_(L) + GS_MAINTHREAD)
        If L <> mainL Then
            luaG_runerror L, "attempt to yield across a C-call boundary"
        Else
            luaG_runerror L, "attempt to yield from outside a coroutine"
        End If
    End If
    MemPutByte L + LS_STATUS, LUA_YIELD
    ci = MemGetLong(L + LS_CI)
    MemPutShort ci + CI_U2_NYIELD, nresults
    If isLuaFrame(ci) Then                         ' inside a hook
        lua_yieldk = 0
        Exit Function
    End If
    MemPutLong ci + CI_U_C_K, k                    ' always save (may be 0)
    If k <> 0 Then MemPutLong ci + CI_U_C_CTX, ctx
    luaD_throw L, LUA_YIELD
    lua_yieldk = 0
End Function

' ldo.c:1030  static void checkmode (lua_State *L, const char *mode,
'                                       const char *x)
Private Sub checkmode(ByVal L As Long, ByVal mode As Long, ByVal x As String)
    Dim ms As String
    If mode <> 0 Then
        ms = CStringA(mode)
        If InStr(1, ms, Left$(x, 1), vbBinaryCompare) = 0 Then
            luaO_pushfstring2 L, "attempt to load a %s chunk (mode is '%s')", x, ms
            luaD_throw L, LUA_ERRSYNTAX
        End If
    End If
End Sub

' ldo.c:1039  static void f_parser (lua_State *L, void *ud)
Private Sub f_parser(ByVal L As Long, ByVal ud As Long)
    Dim cl As Long
    Dim c As Long
    c = zgetc(MemGetLong(ud + SP_Z))
    If c = 27 Then                                  ' LUA_SIGNATURE[0]
        checkmode L, MemGetLong(ud + SP_MODE), "binary"
        cl = luaU_undump(L, MemGetLong(ud + SP_Z), MemGetLong(ud + SP_NAME))
    Else
        checkmode L, MemGetLong(ud + SP_MODE), "text"
        cl = luaY_parser(L, MemGetLong(ud + SP_Z), ud + SP_BUFF, _
                         ud + SP_DYD, MemGetLong(ud + SP_NAME), c)
    End If
    luaF_initupvals L, cl
End Sub

' ldo.c:1056  int luaD_protectedparser (lua_State *L, ZIO *z,
'                                         const char *name, const char *mode)
Public Function luaD_protectedparser(ByVal L As Long, ByVal z As Long, _
                                     ByVal nm As Long, ByVal mode As Long) As Long
    Dim p As Long
    Dim status As Long
    Dim ncc As Long

    p = MemAllocZero(SP_SIZE)
    ncc = MemGetLong(L + LS_NCCALLS)
    MemPutLong L + LS_NCCALLS, ncc + &H10000      ' incnny
    MemPutLong p + SP_Z, z
    MemPutLong p + SP_NAME, nm
    MemPutLong p + SP_MODE, mode
    MemPutLong p + SP_DYD + DD_ACTVAR_ARR, 0
    MemPutLong p + SP_DYD + DD_ACTVAR_SIZE, 0
    MemPutLong p + SP_DYD + DD_GT + LL_ARR, 0
    MemPutLong p + SP_DYD + DD_GT + LL_SIZE, 0
    MemPutLong p + SP_DYD + DD_LABEL + LL_ARR, 0
    MemPutLong p + SP_DYD + DD_LABEL + LL_SIZE, 0
    luaZ_initbuffer L, p + SP_BUFF

    status = luaD_pcall(L, FnPtr(AddressOf f_parser), p, _
                        savestack(L, MemGetLong(L + LS_TOP)), _
                        MemGetLong(L + LS_ERRFUNC))

    luaZ_freebuffer L, p + SP_BUFF
    If MemGetLong(p + SP_DYD + DD_ACTVAR_ARR) <> 0 Then
        luaM_freearray L, MemGetLong(p + SP_DYD + DD_ACTVAR_ARR), _
                       MemGetLong(p + SP_DYD + DD_ACTVAR_SIZE), VD_SIZE
    End If
    If MemGetLong(p + SP_DYD + DD_GT + LL_ARR) <> 0 Then
        luaM_freearray L, MemGetLong(p + SP_DYD + DD_GT + LL_ARR), _
                       MemGetLong(p + SP_DYD + DD_GT + LL_SIZE), LD_SIZE
    End If
    If MemGetLong(p + SP_DYD + DD_LABEL + LL_ARR) <> 0 Then
        luaM_freearray L, MemGetLong(p + SP_DYD + DD_LABEL + LL_ARR), _
                       MemGetLong(p + SP_DYD + DD_LABEL + LL_SIZE), LD_SIZE
    End If
    MemPutLong L + LS_NCCALLS, MemGetLong(L + LS_NCCALLS) - &H10000
    MemFree p
    luaD_protectedparser = status
End Function
