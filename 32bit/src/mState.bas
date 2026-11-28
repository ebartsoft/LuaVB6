Attribute VB_Name = "mState"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\lstate.c (448 lines)
' Header : lstate.h
' Role   : State/thread creation, close, reset, stack init
' Status : WIP - state creation and teardown translated
'
' Function checklist (source line, C name):
'   [x]    71  luai_makeseed
'   [x]    89  luaE_setdebt
'   [x]    99  lua_setcstacklimit
'   [x]   105  luaE_extendCI
'   [x]   122  freeCI
'   [x]   138  luaE_shrinkCI
'   [x]   165  luaE_checkcstack
'   [x]   173  luaE_incCstack
'   [x]   180  stack_init
'   [x]   203  freestack
'   [x]   216  init_registry
'   [x]   231  f_luaopen
'   [x]   249  preinit_thread
'   [x]   269  close_state
'   [x]   288  lua_newthread
'   [x]   315  luaE_freethread
'   [x]   325  luaE_resetthread
'   [x]   345  lua_closethread
'   [x]   358  lua_resetthread
'   [x]   363  lua_newstate
'   [x]   419  lua_close
'   [x]   426  luaE_warning
'   [x]   436  luaE_warnerror
'
' Teardown notes: luaC_freeallobjects is still a no-op and luaD_reallocstack
' does not grow the stack yet, so lua_close leaves individual objects for the
' process to reclaim. Both are marked TODO in their modules.
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'===============================================================================
Option Explicit

' lgc.h:156  GCSTPGC = 2 (GC stopped while building the state)
Private Const GCSTPGC As Long = 2
' lgc.h:125-141  default GC parameters (stored divided by 4)
Private Const LUAI_GENMAJORMUL As Long = 100
Private Const LUAI_GENMINORMUL As Long = 20
Private Const LUAI_GCPAUSE As Long = 200
Private Const LUAI_GCMUL As Long = 100
Private Const LUAI_GCSTEPSIZE As Long = 13

' #define G(L) (L->l_G)
' The trailing underscore keeps the C macro name without colliding with the
' many local variables called 'g' in translated procedures (VB6 is
' case-insensitive, so a plain G would be shadowed by them).
Public Function G_(ByVal L As Long) As Long
    G_ = MemGetLong(L + LS_G)
End Function

'--- debt / C-stack limits -----------------------------------------------------

' lstate.c:89  void luaE_setdebt (global_State *g, l_mem debt)
Public Sub luaE_setdebt(ByVal g As Long, ByVal debt As Long)
    Dim tb As Long
    tb = MemGetLong(g + GS_TOTALBYTES) + MemGetLong(g + GS_GCDEBT)
    If debt < SubW32(tb, MAX_LMEM) Then
        debt = SubW32(tb, MAX_LMEM)   ' totalbytes will be MAX_LMEM
    End If
    MemPutLong g + GS_TOTALBYTES, SubW32(tb, debt)
    MemPutLong g + GS_GCDEBT, debt
End Sub

' lstate.c:99  int lua_setcstacklimit (lua_State *L, unsigned int limit)
Public Function lua_setcstacklimit(ByVal L As Long, ByVal limit As Long) As Long
    lua_setcstacklimit = LUAI_MAXCCALLS
End Function

' #define getCcalls(L) ((L)->nCcalls & 0xffff)
Private Function getCcalls(ByVal L As Long) As Long
    getCcalls = MemGetLong(L + LS_NCCALLS) And &HFFFF&
End Function

'--- CallInfo list -------------------------------------------------------------

' lstate.c:105  CallInfo *luaE_extendCI (lua_State *L)
Public Function luaE_extendCI(ByVal L As Long) As Long
    Dim ci As Long
    Dim cur As Long

    ci = luaM_new(L, CI_SIZE)
    cur = MemGetLong(L + LS_CI)
    MemPutLong cur + CI_NEXT, ci
    MemPutLong ci + CI_PREVIOUS, cur
    MemPutLong ci + CI_NEXT, 0
    MemPutLong ci + CI_U_L_TRAP, 0
    MemPutShort L + LS_NCI, MemGetUShort(L + LS_NCI) + 1
    luaE_extendCI = ci
End Function

' lstate.c:122  static void freeCI (lua_State *L)
Private Sub freeCI(ByVal L As Long)
    Dim ci As Long
    Dim nxt As Long

    ci = MemGetLong(L + LS_CI)
    nxt = MemGetLong(ci + CI_NEXT)
    MemPutLong ci + CI_NEXT, 0
    Do While nxt <> 0
        ci = nxt
        nxt = MemGetLong(ci + CI_NEXT)
        luaM_free L, ci, CI_SIZE
        MemPutShort L + LS_NCI, MemGetUShort(L + LS_NCI) - 1
    Loop
End Sub

' lstate.c:138  void luaE_shrinkCI (lua_State *L)
Public Sub luaE_shrinkCI(ByVal L As Long)
    Dim ci As Long
    Dim nxt As Long
    Dim nxt2 As Long

    ci = MemGetLong(MemGetLong(L + LS_CI) + CI_NEXT)
    If ci = 0 Then Exit Sub
    Do
        nxt = MemGetLong(ci + CI_NEXT)
        If nxt = 0 Then Exit Sub
        nxt2 = MemGetLong(nxt + CI_NEXT)
        MemPutLong ci + CI_NEXT, nxt2
        MemPutShort L + LS_NCI, MemGetUShort(L + LS_NCI) - 1
        luaM_free L, nxt, CI_SIZE
        If nxt2 = 0 Then Exit Sub
        MemPutLong nxt2 + CI_PREVIOUS, ci
        ci = nxt2
    Loop
End Sub

' lstate.c:165  void luaE_checkcstack (lua_State *L)
Public Sub luaE_checkcstack(ByVal L As Long)
    If getCcalls(L) = LUAI_MAXCCALLS Then
        luaG_runerror L, "C stack overflow"
    ElseIf getCcalls(L) >= (LUAI_MAXCCALLS \ 10) * 11 Then
        luaD_errerr L
    End If
End Sub

' lstate.c:173  void luaE_incCstack (lua_State *L)
Public Sub luaE_incCstack(ByVal L As Long)
    MemPutLong L + LS_NCCALLS, MemGetLong(L + LS_NCCALLS) + 1
    If getCcalls(L) >= LUAI_MAXCCALLS Then luaE_checkcstack L
End Sub

'--- stack ---------------------------------------------------------------------

' #define stacksize(L) ((L)->stack_last.p - (L)->stack.p)
Private Function stacksize(ByVal L As Long) As Long
    stacksize = (MemGetLong(L + LS_STACK_LAST) - MemGetLong(L + LS_STACK)) \ SV_SIZE
End Function

' lstate.c:180  static void stack_init (lua_State *L1, lua_State *L)
Private Sub stack_init(ByVal l1 As Long, ByVal L As Long)
    Dim i As Long
    Dim ci As Long
    Dim stk As Long

    ' initialize stack array
    stk = luaM_newvector(L, BASIC_STACK_SIZE + EXTRA_STACK, SV_SIZE)
    MemPutLong l1 + LS_STACK, stk
    MemPutLong l1 + LS_TBCLIST, stk
    For i = 0 To BASIC_STACK_SIZE + EXTRA_STACK - 1
        setnilvalue stk + i * SV_SIZE       ' erase new stack
    Next i
    MemPutLong l1 + LS_TOP, stk
    MemPutLong l1 + LS_STACK_LAST, stk + BASIC_STACK_SIZE * SV_SIZE

    ' initialize first ci
    ci = l1 + LS_BASE_CI
    MemPutLong ci + CI_NEXT, 0
    MemPutLong ci + CI_PREVIOUS, 0
    MemPutShort ci + CI_CALLSTATUS, CIST_C
    MemPutLong ci + CI_FUNC, stk
    MemPutLong ci + CI_U_C_K, 0
    MemPutShort ci + CI_NRESULTS, 0
    setnilvalue stk                          ' 'function' entry for this ci
    MemPutLong l1 + LS_TOP, stk + SV_SIZE
    MemPutLong ci + CI_TOP, stk + SV_SIZE + LUA_MINSTACK * SV_SIZE
    MemPutLong l1 + LS_CI, ci
End Sub

' lstate.c:203  static void freestack (lua_State *L)
Private Sub freestack(ByVal L As Long)
    If MemGetLong(L + LS_STACK) = 0 Then Exit Sub   ' stack not built yet
    MemPutLong L + LS_CI, L + LS_BASE_CI            ' free entire ci list
    freeCI L
    luaM_freearray L, MemGetLong(L + LS_STACK), stacksize(L) + EXTRA_STACK, SV_SIZE
End Sub

'--- registry ------------------------------------------------------------------

' lstate.c:216  static void init_registry (lua_State *L, global_State *g)
Private Sub init_registry(ByVal L As Long, ByVal g As Long)
    Dim registry As Long
    Dim arr As Long

    registry = luaH_new(L)
    sethvalue L, g + GS_L_REGISTRY, registry
    luaH_resize L, registry, LUA_RIDX_LAST, 0
    arr = MemGetLong(registry + TB_ARRAY)
    ' registry[LUA_RIDX_MAINTHREAD] = L
    setthvalue L, arr + (LUA_RIDX_MAINTHREAD - 1) * TV_SIZE, L
    ' registry[LUA_RIDX_GLOBALS] = new table
    sethvalue L, arr + (LUA_RIDX_GLOBALS - 1) * TV_SIZE, luaH_new(L)
End Sub

'--- state opening -------------------------------------------------------------

' lstate.c:231  static void f_luaopen (lua_State *L, void *ud)
Public Sub f_luaopen(ByVal L As Long, ByVal ud As Long)
    stack_init L, L
    init_registry L, G_(L)
    luaS_init L
    luaT_init L
    luaX_init L
    MemPutByte G_(L) + GS_GCSTP, 0                ' allow GC
    setnilvalue G_(L) + GS_NILVALUE               ' state is complete
End Sub

' lstate.c:249  static void preinit_thread (lua_State *L, global_State *g)
Private Sub preinit_thread(ByVal L As Long, ByVal g As Long)
    MemPutLong L + LS_G, g
    MemPutLong L + LS_STACK, 0
    MemPutLong L + LS_CI, 0
    MemPutShort L + LS_NCI, 0
    MemPutLong L + LS_TWUPS, L                    ' no upvalues
    MemPutLong L + LS_NCCALLS, 0
    MemPutLong L + LS_ERRORJMP, 0
    MemPutLong L + LS_HOOK, 0
    MemPutLong L + LS_HOOKMASK, 0
    MemPutLong L + LS_BASEHOOKCOUNT, 0
    MemPutByte L + LS_ALLOWHOOK, 1
    MemPutLong L + LS_HOOKCOUNT, 0                ' resethookcount
    MemPutLong L + LS_OPENUPVAL, 0
    MemPutByte L + LS_STATUS, LUA_OK
    MemPutLong L + LS_ERRFUNC, 0
    MemPutLong L + LS_OLDPC, 0
End Sub

'--- seed ----------------------------------------------------------------------

' lstate.c:71  static unsigned int luai_makeseed (lua_State *L)
Private Function luai_makeseed(ByVal L As Long) As Long
    Dim buff(0 To 11) As Byte
    Dim h As Long
    Dim fp As Long

    h = crt_time(0)
    fp = FnPtr(AddressOf lua_newstate)
    MemPutLong VarPtr(buff(0)), L        ' heap variable
    MemPutLong VarPtr(buff(4)), VarPtr(h) ' local variable
    MemPutLong VarPtr(buff(8)), fp       ' public function
    luai_makeseed = luaS_hash(VarPtr(buff(0)), 12, h)
End Function

' #define addbuff(b,p,e) { size_t t = cast_sizet(e); memcpy(b+p,&t,sizeof(t)); ... }

'--- close ---------------------------------------------------------------------

' lstate.c:269  static void close_state (lua_State *L)
Private Sub close_state(ByVal L As Long)
    Dim g As Long

    g = G_(L)
    If Not completestate(g) Then                   ' partially built state?
        luaC_freeallobjects L
    Else                                           ' fully built state
        MemPutLong L + LS_CI, L + LS_BASE_CI       ' unwind CallInfo list
        MemPutLong L + LS_ERRFUNC, 0
        Call luaD_closeprotected(L, 1, LUA_OK)     ' close all upvalues
        MemPutLong L + LS_TOP, MemGetLong(L + LS_STACK) + SV_SIZE
        luaC_freeallobjects L
    End If
    luaM_freearray L, MemGetLong(g + GS_STRT_HASH), MemGetLong(g + GS_STRT_SIZE), 4
    freestack L
    ' (*g->frealloc)(g->ud, fromstate(L), sizeof(LG), 0)
    CallAlloc MemGetLong(g + GS_FREALLOC), MemGetLong(g + GS_UD), L - LX_L, LG_SIZE, 0
End Sub

'--- threads -------------------------------------------------------------------

' lstate.c:288  lua_State *lua_newthread (lua_State *L)
Public Function lua_newthread(ByVal L As Long) As Long
    Dim g As Long
    Dim o As Long
    Dim l1 As Long
    Dim top As Long
    Dim mainL As Long

    g = G_(L)
    luaC_checkGC L
    ' create new thread; the GCObject header is at offsetof(LX, l)
    o = luaC_newobjdt(L, LUA_TTHREAD, LX_SIZE, LX_L)
    l1 = o
    top = MemGetLong(L + LS_TOP)
    setthvalue L, top, l1                          ' anchor on L's stack
    MemPutLong L + LS_TOP, top + SV_SIZE           ' api_incr_top

    preinit_thread l1, g
    MemPutLong l1 + LS_HOOKMASK, MemGetLong(L + LS_HOOKMASK)
    MemPutLong l1 + LS_BASEHOOKCOUNT, MemGetLong(L + LS_BASEHOOKCOUNT)
    MemPutLong l1 + LS_HOOK, MemGetLong(L + LS_HOOK)
    MemPutLong l1 + LS_HOOKCOUNT, MemGetLong(l1 + LS_BASEHOOKCOUNT)

    ' initialize L1 extra space (lua_getextraspace)
    mainL = MemGetLong(g + GS_MAINTHREAD)
    MemCopy l1 - LX_L, mainL - LX_L, LUA_EXTRASPACE
    stack_init l1, L
    lua_newthread = l1
End Function

' lstate.c:315  void luaE_freethread (lua_State *L, lua_State *L1)
Public Sub luaE_freethread(ByVal L As Long, ByVal l1 As Long)
    luaF_closeupval l1, MemGetLong(l1 + LS_STACK)  ' close all upvalues
    freestack l1
    luaM_free L, l1 - LX_L, LX_SIZE
End Sub

' lstate.c:325  int luaE_resetthread (lua_State *L, int status)
Public Function luaE_resetthread(ByVal L As Long, ByVal status As Long) As Long
    Dim ci As Long
    Dim stk As Long

    ci = L + LS_BASE_CI
    MemPutLong L + LS_CI, ci                       ' unwind CallInfo list
    stk = MemGetLong(L + LS_STACK)
    setnilvalue stk                                ' 'function' entry
    MemPutLong ci + CI_FUNC, stk
    MemPutShort ci + CI_CALLSTATUS, CIST_C
    If status = LUA_YIELD Then status = LUA_OK
    MemPutByte L + LS_STATUS, LUA_OK               ' so __close can run
    MemPutLong L + LS_ERRFUNC, 0
    status = luaD_closeprotected(L, 1, status)
    If status <> LUA_OK Then                       ' errors?
        luaD_seterrorobj L, status, stk + SV_SIZE
    Else
        MemPutLong L + LS_TOP, stk + SV_SIZE
    End If
    MemPutLong ci + CI_TOP, MemGetLong(L + LS_TOP) + LUA_MINSTACK * SV_SIZE
    luaD_reallocstack L, (MemGetLong(ci + CI_TOP) - stk) \ SV_SIZE, 0
    luaE_resetthread = status
End Function

' lstate.c:345  int lua_closethread (lua_State *L, lua_State *from)
Public Function lua_closethread(ByVal L As Long, ByVal from As Long) As Long
    Dim status As Long
    If from <> 0 Then
        MemPutLong L + LS_NCCALLS, getCcalls(from)
    Else
        MemPutLong L + LS_NCCALLS, 0
    End If
    status = luaE_resetthread(L, MemGetByte(L + LS_STATUS))
    lua_closethread = status
End Function

' lstate.c:358  int lua_resetthread (lua_State *L)
Public Function lua_resetthread(ByVal L As Long) As Long
    lua_resetthread = lua_closethread(L, 0)
End Function

'--- create / close ------------------------------------------------------------

' lstate.c:363  lua_State *lua_newstate (lua_Alloc f, void *ud)
Public Function lua_newstate(ByVal f As Long, ByVal ud As Long) As Long
    Dim i As Long
    Dim L As Long
    Dim g As Long
    Dim lg As Long

    #If ASDLL Then
        StartVBRuntime
    #End If

    lg = CallAlloc(f, ud, 0, LUA_TTHREAD, LG_SIZE)
    If lg = 0 Then Exit Function
    MemZero lg, LG_SIZE
    L = lg + LG_L + LX_L
    g = lg + LG_G

    MemPutByte L + LS_TT, LUA_VTHREAD
    MemPutByte g + GS_CURRENTWHITE, Pow2(WHITE0BIT)
    MemPutByte L + LS_MARKED, luaC_white(g)
    preinit_thread L, g

    MemPutLong g + GS_ALLGC, L                     ' only object: main thread
    MemPutLong L + LS_NEXT, 0
    ' incnny(L): main thread is always non-yieldable
    MemPutLong L + LS_NCCALLS, MemGetLong(L + LS_NCCALLS) + &H10000

    MemPutLong g + GS_FREALLOC, f
    MemPutLong g + GS_UD, ud
    MemPutLong g + GS_WARNF, 0
    MemPutLong g + GS_UD_WARN, 0
    MemPutLong g + GS_MAINTHREAD, L
    MemPutLong g + GS_SEED, luai_makeseed(L)
    MemPutByte g + GS_GCSTP, GCSTPGC               ' no GC while building
    ' g->strt is already zeroed
    setnilvalue g + GS_L_REGISTRY
    MemPutLong g + GS_PANIC, 0
    MemPutByte g + GS_GCSTATE, GCSpause
    MemPutByte g + GS_GCKIND, KGC_INC
    MemPutByte g + GS_GCSTOPEM, 0
    MemPutByte g + GS_GCEMERGENCY, 0
    ' object lists are already zeroed
    MemPutLong g + GS_TOTALBYTES, LG_SIZE
    MemPutLong g + GS_GCDEBT, 0
    MemPutLong g + GS_LASTATOMIC, 0
    setivalue g + GS_NILVALUE, 0                   ' state not built yet

    MemPutByte g + GS_GCPAUSE, LUAI_GCPAUSE \ 4
    MemPutByte g + GS_GCSTEPMUL, LUAI_GCMUL \ 4
    MemPutByte g + GS_GCSTEPSIZE, LUAI_GCSTEPSIZE
    MemPutByte g + GS_GENMAJORMUL, LUAI_GENMAJORMUL \ 4
    MemPutByte g + GS_GENMINORMUL, LUAI_GENMINORMUL
    For i = 0 To LUA_NUMTAGS - 1
        MemPutLong g + GS_MT + i * 4, 0
    Next i

    If luaD_rawrunprotected(L, FnPtr(AddressOf f_luaopen), 0) <> LUA_OK Then
        ' memory allocation error: free partial state
        close_state L
        lua_newstate = 0
    Else
        lua_newstate = L
    End If
End Function

' lstate.c:419  void lua_close (lua_State *L)
Public Sub lua_close(ByVal L As Long)
    L = MemGetLong(G_(L) + GS_MAINTHREAD)          ' only main thread closes
    close_state L
End Sub

'--- warnings ------------------------------------------------------------------

' lstate.c:426  void luaE_warning (lua_State *L, const char *msg, int tocont)
Public Sub luaE_warning(ByVal L As Long, ByVal msg As Long, ByVal tocont As Long)
    Dim g As Long
    Dim wf As Long
    g = G_(L)
    wf = MemGetLong(g + GS_WARNF)
    If wf <> 0 Then
        CallWarn wf, MemGetLong(g + GS_UD_WARN), msg, tocont
    End If
End Sub

' lstate.c:436  void luaE_warnerror (lua_State *L, const char *where)
Public Sub luaE_warnerror(ByVal L As Long, ByVal where As Long)
    Dim errobj As Long
    Dim msg As Long
    Dim p As Long

    errobj = (MemGetLong(L + LS_TOP) - TV_SIZE)  ' error object
    If ttisstring(errobj) Then
        msg = getstr(tsvalue(errobj))
    Else
        msg = AllocCStringA("error object is not a string")
    End If

    p = AllocCStringA("error in ")
    luaE_warning L, p, 1
    MemFree p
    luaE_warning L, where, 1
    p = AllocCStringA(" (")
    luaE_warning L, p, 1
    MemFree p
    luaE_warning L, msg, 1
    p = AllocCStringA(")")
    luaE_warning L, p, 0
    MemFree p

    If Not ttisstring(errobj) Then MemFree msg
End Sub
