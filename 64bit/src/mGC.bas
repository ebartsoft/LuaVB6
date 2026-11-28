Attribute VB_Name = "mGC"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\lgc.c (1753 lines)
' Header : lgc.h
' Role   : Incremental/generational garbage collector
' Status : COMPLETE (verified by TestGC)
'
' Do not rename this module: the translation ledger and the porting guide
' reference it by this name. Keep the C function names (VB6 is case-insensitive).
'
' Function checklist (source line, C name):
'   [x]   125  getgclist
'   [x]   149  linkgclist_
'   [x]   172  clearkey
'   [x]   186  iscleared
'   [x]   209  luaC_barrier_
'   [x]   231  luaC_barrierback_
'   [x]   244  luaC_fix
'   [x]   259  luaC_newobjdt
'   [x]   271  luaC_newobj
'   [x]   298  reallymarkobject
'   [x]   339  markmt
'   [x]   349  markbeingfnz
'   [x]   371  remarkupvals
'   [x]   398  cleargraylists
'   [x]   407  restartcollection
'   [x]   434  genlink
'   [x]   450  traverseweakvalue
'   [x]   484  traverseephemeron
'   [x]   527  traversestrongtable
'   [x]   546  traversetable
'   [x]   569  traverseudata
'   [x]   584  traverseproto
'   [x]   599  traverseCclosure
'   [x]   610  traverseLclosure
'   [x]   633  traversethread
'   [x]   664  propagatemark
'   [x]   681  propagateall
'   [x]   696  convergeephemerons
'   [x]   730  clearbykeys
'   [x]   749  clearbyvalues
'   [x]   770  freeupval
'   [x]   777  freeobj
'   [x]   834  sweeplist
'   [x]   861  sweeptolive
'   [x]   881  checkSizes
'   [x]   896  udata2finalize
'   [x]   911  dothecall
'   [x]   917  GCTM
'   [x]   948  runafewfinalizers
'   [x]   960  callallpendingfinalizers
'   [x]   970  findlast
'   [x]   984  separatetobefnz
'   [x]  1007  checkpointer
'   [x]  1017  correctpointers
'   [x]  1029  luaC_checkfinalizer
'   [x]  1069  setpause
'   [x]  1089  sweep2old
'   [x]  1125  sweepgen
'   [x]  1166  whitelist
'   [x]  1182  correctgraylist
'   [x]  1215  correctgraylists
'   [x]  1231  markold
'   [x]  1247  finishgencycle
'   [x]  1261  youngcollection
'   [x]  1302  atomic2gen
'   [x]  1328  setminordebt
'   [x]  1339  entergen
'   [x]  1355  enterinc
'   [x]  1370  luaC_changemode
'   [x]  1385  fullgen
'   [x]  1412  stepgenfull
'   [x]  1452  genstep
'   [x]  1496  entersweep
'   [x]  1508  deletelist
'   [x]  1521  luaC_freeallobjects
'   [x]  1535  atomic
'   [x]  1578  sweepstep
'   [x]  1595  singlestep
'   [x]  1662  luaC_runtilstate
'   [x]  1677  incstep
'   [x]  1700  luaC_step
'   [x]  1720  fullinc
'   [x]  1740  luaC_fullgc
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'===============================================================================
Option Explicit

' lgc.c:35-53  collector tunables.
Private Const GCSWEEPMAX As Long = 100
Private Const GCFINMAX As Long = 10
Private Const GCFINALIZECOST As Long = 50
' WORK2MEM = sizeof(TValue)
Private Const WORK2MEM As Long = 16
Private Const PAUSEADJ As Long = 100

' lgc.h:155-157  collector stop bits.
Public Const GCSTPUSR As Long = 1
Public Const GCSTPGC As Long = 2
Public Const GCSTPCLS As Long = 4

' mask with all color bits and all GC bits (lgc.c:63-67)
Private Const MASKCOLORS As Long = 56           ' BLACKMASK | WHITEBITS
Private Const MASKGCBITS As Long = 63           ' MASKCOLORS | AGEBITS

'--- GC object header helpers (lgc.h macros) ----------------------------------
' Bit layout of 'marked' (lgc.h:75-84, 106-118):
'   bits 0-2 age, bit 3 WHITE0, bit 4 WHITE1, bit 5 BLACK, bit 6 FINALIZED.
Public Const WHITE0BIT As Long = 3
Public Const WHITE1BIT As Long = 4
Public Const BLACKBIT As Long = 5
Public Const FINALIZEDBIT As Long = 6
Public Const TESTBIT As Long = 7
Public Const WHITEBITS As Long = 24            ' (1<<3) | (1<<4)
Public Const BLACKMASK As Long = 32            ' 1<<5
Public Const COLORBITS As Long = 56            ' WHITEBITS | BLACKMASK (0x38)
Public Const AGEBITS As Long = 7
Public Const G_NEW As Long = 0
Public Const G_SURVIVAL As Long = 1
Public Const G_OLD0 As Long = 2
Public Const G_OLD1 As Long = 3
Public Const G_OLD As Long = 4
Public Const G_TOUCHED1 As Long = 5
Public Const G_TOUCHED2 As Long = 6

' #define iswhite(x) testbits((x)->marked, WHITEBITS)
Public Function iswhite(ByVal o As Long) As Boolean
    iswhite = (MemGetByte(o + GC_MARKED) And WHITEBITS) <> 0
End Function

' #define isblack(x) testbit((x)->marked, BLACKBIT)
Public Function isblack(ByVal o As Long) As Boolean
    isblack = (MemGetByte(o + GC_MARKED) And BLACKMASK) <> 0
End Function

' #define isgray(x) (!testbits((x)->marked, WHITEBITS | bitmask(BLACKBIT)))
Private Function isgray(ByVal o As Long) As Boolean
    isgray = ((MemGetByte(o + GC_MARKED) And COLORBITS) = 0)
End Function

' #define otherwhite(g) ((g)->currentwhite ^ WHITEBITS)
Public Function otherwhite(ByVal g As Long) As Long
    otherwhite = MemGetByte(g + GS_CURRENTWHITE) Xor WHITEBITS
End Function

' #define isdeadm(ow,m) ((m) & (ow))
Private Function isdeadm(ByVal ow As Long, ByVal marked As Long) As Boolean
    isdeadm = ((marked And ow) <> 0)
End Function

' #define isdead(g,v) isdeadm(otherwhite(g), (v)->marked)
Public Function isdead(ByVal g As Long, ByVal o As Long) As Boolean
    isdead = (MemGetByte(o + GC_MARKED) And otherwhite(g)) <> 0
End Function

' #define changewhite(x) ((x)->marked ^= WHITEBITS)
Public Sub changewhite(ByVal o As Long)
    MemPutByte o + GC_MARKED, MemGetByte(o + GC_MARKED) Xor WHITEBITS
End Sub

' #define luaC_white(g) cast_byte((g)->currentwhite & WHITEBITS)
Public Function luaC_white(ByVal g As Long) As Long
    luaC_white = MemGetByte(g + GS_CURRENTWHITE) And WHITEBITS
End Function

' #define set2gray(x) resetbits(x->marked, maskcolors)
Private Sub set2gray(ByVal o As Long)
    MemPutByte o + GC_MARKED, MemGetByte(o + GC_MARKED) And Not MASKCOLORS
End Sub

' #define set2black(x) (marked = (marked & ~WHITEBITS) | BLACKMASK)
Private Sub set2black(ByVal o As Long)
    MemPutByte o + GC_MARKED, (MemGetByte(o + GC_MARKED) And Not WHITEBITS) Or BLACKMASK
End Sub

' #define makewhite(g,x) (marked = (marked & ~maskcolors) | luaC_white(g))
Private Sub makewhite(ByVal g As Long, ByVal o As Long)
    MemPutByte o + GC_MARKED, (MemGetByte(o + GC_MARKED) And Not MASKCOLORS) Or luaC_white(g)
End Sub

' #define nw2black(x) l_setbit((x)->marked, BLACKBIT)
Private Sub nw2black(ByVal o As Long)
    MemPutByte o + GC_MARKED, MemGetByte(o + GC_MARKED) Or BLACKMASK
End Sub

' #define getage(o) ((o)->marked & AGEBITS)
Public Function getage(ByVal o As Long) As Long
    getage = MemGetByte(o + GC_MARKED) And AGEBITS
End Function

' #define setage(o,a) ((o)->marked = cast_byte(((o)->marked & (~AGEBITS)) | a))
Public Sub setage(ByVal o As Long, ByVal a As Long)
    MemPutByte o + GC_MARKED, (MemGetByte(o + GC_MARKED) And Not AGEBITS) Or a
End Sub

' #define isold(o) (getage(o) > G_SURVIVAL)
Private Function isold(ByVal o As Long) As Boolean
    isold = (getage(o) > G_SURVIVAL)
End Function

' #define changeage(o,f,t) ((o)->marked ^= ((f)^(t)))
Private Sub changeage(ByVal o As Long, ByVal fromAge As Long, ByVal toAge As Long)
    MemPutByte o + GC_MARKED, MemGetByte(o + GC_MARKED) Xor (fromAge Xor toAge)
End Sub

' #define tofinalize(x) testbit((x)->marked, FINALIZEDBIT)
Private Function tofinalize(ByVal o As Long) As Boolean
    tofinalize = ((MemGetByte(o + GC_MARKED) And Pow2(FINALIZEDBIT)) <> 0)
End Function

' #define upisopen(uv) ((uv)->v.p != &(uv)->u.value)
Private Function upisopen(ByVal uv As Long) As Boolean
    upisopen = (MemGetLong(uv + UV_V) <> uv + UV_VALUE)
End Function

' #define isintwups(L) ((L)->twups != L)
Private Function isintwups(ByVal th As Long) As Boolean
    isintwups = (MemGetLong(th + LS_TWUPS) <> th)
End Function

' #define issweepphase(g) (GCSswpallgc <= gcstate && gcstate <= GCSswpend)
Private Function issweepphase(ByVal g As Long) As Boolean
    Dim st As Long
    st = MemGetByte(g + GS_GCSTATE)
    issweepphase = (st >= GCSswpallgc And st <= GCSswpend)
End Function

' #define keepinvariant(g) ((g)->gcstate <= GCSatomic)
Private Function keepinvariant(ByVal g As Long) As Boolean
    keepinvariant = (MemGetByte(g + GS_GCSTATE) <= GCSatomic)
End Function

' #define gcrunning(g) ((g)->gcstp == 0)
Private Function gcrunning(ByVal g As Long) As Boolean
    gcrunning = (MemGetByte(g + GS_GCSTP) = 0)
End Function

' #define isdecGCmodegen(g) (gckind == KGC_GEN || lastatomic != 0)
Private Function isdecGCmodegen(ByVal g As Long) As Boolean
    isdecGCmodegen = (MemGetByte(g + GS_GCKIND) = KGC_GEN) Or _
                     (MemGetLong(g + GS_LASTATOMIC) <> 0)
End Function

' #define getgcparam(p) ((p) * 4)
Private Function getgcparam(ByVal p As Long) As Long
    getgcparam = p * 4
End Function

' #define setgcparam(p,v) ((p) = (v) / 4)
Private Sub setgcparam(ByVal paddr As Long, ByVal v As Long)
    MemPutByte paddr, v \ 4
End Sub

' #define gettotalbytes(g) ((g)->totalbytes + (g)->GCdebt)
Private Function gettotalbytes(ByVal g As Long) As Long
    gettotalbytes = MemGetLong(g + GS_TOTALBYTES) + MemGetLong(g + GS_GCDEBT)
End Function

' #define gcvalueN(o) (iscollectable(o) ? gcvalue(o) : NULL)
Private Function gcvalueN(ByVal o As Long) As Long
    If iscollectable(o) Then gcvalueN = gcvalue(o)
End Function

' #define valiswhite(x) (iscollectable(x) && iswhite(gcvalue(x)))
Private Function valiswhite(ByVal o As Long) As Boolean
    If iscollectable(o) Then valiswhite = iswhite(gcvalue(o))
End Function

' #define gco2t(o) ((Table *)cast(GCObject *, (o))) etc. are identity casts in
' this port: every collectable object starts with the CommonHeader at offset 0.
' The only special case is lua_State, whose header is at the same address as L.

'--- generic list helpers ------------------------------------------------------

' lgc.c:125  static GCObject **getgclist (GCObject *o)
' Returns the ADDRESS of the object's 'gclist' field.
Private Function getgclist(ByVal o As Long) As Long
    Select Case MemGetByte(o + GC_TT)
        Case LUA_VTABLE:    getgclist = o + TB_GCLIST
        Case LUA_VLCL:      getgclist = o + LC_GCLIST
        Case LUA_VCCL:      getgclist = o + CC_GCLIST
        Case LUA_VTHREAD:   getgclist = o + LS_GCLIST
        Case LUA_VPROTO:    getgclist = o + P_GCLIST
        Case LUA_VUSERDATA: getgclist = o + UD_GCLIST
        Case Else:          getgclist = 0
    End Select
End Function

' lgc.c:149  static void linkgclist_ (GCObject *o, GCObject **pnext,
'                                    GCObject **list)
Private Sub linkgclist_(ByVal o As Long, ByVal pnext As Long, ByVal listAddr As Long)
    MemPutLong pnext, MemGetLong(listAddr)
    MemPutLong listAddr, o
    set2gray o
End Sub

' #define linkobjgclist(o,p) linkgclist_(obj2gco(o), getgclist(o), &(p))
Private Sub linkobjgclist(ByVal o As Long, ByVal listAddr As Long)
    linkgclist_ o, getgclist(o), listAddr
End Sub

'--- barriers ------------------------------------------------------------------

' lgc.c:209  void luaC_barrier_ (lua_State *L, GCObject *o, GCObject *v)
Public Sub luaC_barrier_(ByVal L As Long, ByVal o As Long, ByVal v As Long)
    Dim g As Long
    g = G_(L)
    If keepinvariant(g) Then                       ' must keep invariant?
        reallymarkobject g, v                      ' restore invariant
        If isold(o) Then setage v, G_OLD0          ' restore generational invariant
    Else                                           ' sweep phase
        If MemGetByte(g + GS_GCKIND) = KGC_INC Then makewhite g, o
    End If
End Sub

' lgc.c:231  void luaC_barrierback_ (lua_State *L, GCObject *o)
Public Sub luaC_barrierback_(ByVal L As Long, ByVal o As Long)
    Dim g As Long
    g = G_(L)
    If getage(o) = G_TOUCHED2 Then                 ' already in gray list?
        set2gray o                                 ' make it gray to become touched1
    Else
        linkobjgclist o, g + GS_GRAYAGAIN          ' link it in 'grayagain'
    End If
    If isold(o) Then setage o, G_TOUCHED1          ' touched in current cycle
End Sub

' lgc.h:175  luaC_objbarrier(L,p,o)
Public Sub luaC_objbarrier(ByVal L As Long, ByVal p As Long, ByVal o As Long)
    If isblack(p) And iswhite(o) Then
        Call luaC_barrier_(L, p, o)
    End If
End Sub

' lgc.h:179  luaC_barrier(L,p,v)
Public Sub luaC_barrier(ByVal L As Long, ByVal p As Long, ByVal v As Long)
    If iscollectable(v) Then luaC_objbarrier L, p, gcvalue(v)
End Sub

' lgc.h:182  luaC_objbarrierback(L,p,o)
Public Sub luaC_objbarrierback(ByVal L As Long, ByVal p As Long, ByVal o As Long)
    If isblack(p) And iswhite(o) Then
        Call luaC_barrierback_(L, p)
    End If
End Sub

' lgc.h:185  luaC_barrierback(L,p,v)
Public Sub luaC_barrierback(ByVal L As Long, ByVal p As Long, ByVal v As Long)
    If iscollectable(v) Then luaC_objbarrierback L, p, gcvalue(v)
End Sub

' lgc.c:244  void luaC_fix (lua_State *L, GCObject *o)
' Objects fixed here are never collected: gray them forever and move them
' from 'allgc' to 'fixedgc'.
Public Sub luaC_fix(ByVal L As Long, ByVal o As Long)
    Dim g As Long
    g = G_(L)
    set2gray o
    setage o, G_OLD
    MemPutLong g + GS_ALLGC, MemGetLong(o + GC_NEXT)
    MemPutLong o + GC_NEXT, MemGetLong(g + GS_FIXEDGC)
    MemPutLong g + GS_FIXEDGC, o
End Sub

' lgc.c:259  GCObject *luaC_newobjdt (lua_State *L, int tt, size_t sz,
'                                      size_t offset)
Public Function luaC_newobjdt(ByVal L As Long, ByVal tt As Long, ByVal sz As Long, ByVal offset As Long) As Long
    Dim g As Long
    Dim p As Long
    Dim o As Long

    g = G_(L)
    p = luaM_newobject(L, novariant(tt), sz)
    o = p + offset
    MemPutByte o + GC_MARKED, luaC_white(g)
    MemPutByte o + GC_TT, tt
    MemPutLong o + GC_NEXT, MemGetLong(g + GS_ALLGC)
    MemPutLong g + GS_ALLGC, o
    luaC_newobjdt = o
End Function

' lgc.c:271  GCObject *luaC_newobj (lua_State *L, int tt, size_t sz)
Public Function luaC_newobj(ByVal L As Long, ByVal tt As Long, ByVal sz As Long) As Long
    luaC_newobj = luaC_newobjdt(L, tt, sz, 0)
End Function

'--- mark functions ------------------------------------------------------------

' lgc.c:298  static void reallymarkobject (global_State *g, GCObject *o)
Private Sub reallymarkobject(ByVal g As Long, ByVal o As Long)
    Dim u As Long
    Dim uv As Long

    Select Case MemGetByte(o + GC_TT)
        Case LUA_VSHRSTR, LUA_VLNGSTR
            set2black o                            ' nothing to visit
        Case LUA_VUPVAL
            uv = o
            If upisopen(uv) Then
                set2gray uv                        ' open upvalues are kept gray
            Else
                set2black uv                       ' closed upvalues are visited here
            End If
            markvalue g, MemGetLong(uv + UV_V)     ' mark its content
        Case LUA_VUSERDATA
            u = o
            If MemGetUShort(u + UD_NUVALUE) = 0 Then
                markobjectN g, MemGetLong(u + UD_METATABLE)
                set2black u                        ' nothing else to mark
            Else
                linkobjgclist o, g + GS_GRAY       ' to be visited later
            End If
        Case LUA_VLCL, LUA_VCCL, LUA_VTABLE, LUA_VTHREAD, LUA_VPROTO
            linkobjgclist o, g + GS_GRAY           ' to be visited later
        Case Else
            ' lua_assert(0)
    End Select
End Sub

' #define markvalue(g,o) { if (valiswhite(o)) reallymarkobject(g,gcvalue(o)); }
Private Sub markvalue(ByVal g As Long, ByVal o As Long)
    If valiswhite(o) Then reallymarkobject g, gcvalue(o)
End Sub

' #define markkey(g,n) { if keyiswhite(n) reallymarkobject(g,gckey(n)); }
Private Sub markkey(ByVal g As Long, ByVal n As Long)
    If keyiscollectable(n) Then
        If iswhite(gckey(n)) Then reallymarkobject g, gckey(n)
    End If
End Sub

' #define markobject(g,t) { if (iswhite(t)) reallymarkobject(g, obj2gco(t)); }
Private Sub markobject(ByVal g As Long, ByVal t As Long)
    If iswhite(t) Then reallymarkobject g, t
End Sub

' #define markobjectN(g,t) { if (t) markobject(g,t); }
Private Sub markobjectN(ByVal g As Long, ByVal t As Long)
    If t <> 0 Then markobject g, t
End Sub

' lgc.c:339  static void markmt (global_State *g)
Private Sub markmt(ByVal g As Long)
    Dim i As Long
    For i = 0 To LUA_NUMTAGS - 1
        markobjectN g, MemGetLong(g + GS_MT + i * 4)
    Next i
End Sub

' lgc.c:349  static lu_mem markbeingfnz (global_State *g)
Private Function markbeingfnz(ByVal g As Long) As Long
    Dim o As Long
    Dim count As Long
    o = MemGetLong(g + GS_TOBEFNZ)
    Do While o <> 0
        count = count + 1
        markobject g, o
        o = MemGetLong(o + GC_NEXT)
    Loop
    markbeingfnz = count
End Function

' lgc.c:371  static int remarkupvals (global_State *g)
Private Function remarkupvals(ByVal g As Long) As Long
    Dim p As Long
    Dim thread As Long
    Dim uv As Long
    Dim work As Long

    p = g + GS_TWUPS
    Do
        thread = MemGetLong(p)
        If thread = 0 Then Exit Do
        work = work + 1
        If (Not iswhite(thread)) And MemGetLong(thread + LS_OPENUPVAL) <> 0 Then
            p = thread + LS_TWUPS                ' keep marked thread with upvalues
        Else
            MemPutLong p, MemGetLong(thread + LS_TWUPS)      ' remove thread from list
            MemPutLong thread + LS_TWUPS, thread             ' mark out of list
            uv = MemGetLong(thread + LS_OPENUPVAL)
            Do While uv <> 0
                work = work + 1
                If Not iswhite(uv) Then          ' upvalue already visited?
                    markvalue g, MemGetLong(uv + UV_V)
                End If
                uv = MemGetLong(uv + UV_OPEN_NEXT)
            Loop
        End If
    Loop
    remarkupvals = work
End Function

' lgc.c:398  static void cleargraylists (global_State *g)
Private Sub cleargraylists(ByVal g As Long)
    MemPutLong g + GS_GRAY, 0
    MemPutLong g + GS_GRAYAGAIN, 0
    MemPutLong g + GS_WEAK, 0
    MemPutLong g + GS_ALLWEAK, 0
    MemPutLong g + GS_EPHEMERON, 0
End Sub

' lgc.c:407  static void restartcollection (global_State *g)
Private Sub restartcollection(ByVal g As Long)
    cleargraylists g
    markobject g, MemGetLong(g + GS_MAINTHREAD)
    markvalue g, g + GS_L_REGISTRY
    markmt g
    markbeingfnz g                                ' mark any finalizing object left
End Sub

'================================================================================
' Traverse functions
'================================================================================

' lgc.c:434  static void genlink (global_State *g, GCObject *o)
Private Sub genlink(ByVal g As Long, ByVal o As Long)
    If getage(o) = G_TOUCHED1 Then                ' touched in this cycle?
        linkobjgclist o, g + GS_GRAYAGAIN         ' link it back in 'grayagain'
    ElseIf getage(o) = G_TOUCHED2 Then
        changeage o, G_TOUCHED2, G_OLD            ' advance age
    End If
End Sub

' lgc.c:172  static void clearkey (Node *n)
Private Sub clearkey(ByVal n As Long)
    If isempty(gval(n)) Then
        If keyiscollectable(n) Then setdeadkey n  ' unused key; remove it
    End If
End Sub

' lgc.c:186  static int iscleared (global_State *g, const GCObject *o)
Private Function iscleared(ByVal g As Long, ByVal o As Long) As Boolean
    If o = 0 Then Exit Function                    ' non-collectable value
    If novariant(MemGetByte(o + GC_TT)) = LUA_TSTRING Then
        markobject g, o                            ' strings are never weak
        Exit Function
    End If
    iscleared = iswhite(o)
End Function

' lgc.c:450  static void traverseweakvalue (global_State *g, Table *h)
Private Sub traverseweakvalue(ByVal g As Long, ByVal h As Long)
    Dim n As Long
    Dim limit As Long
    Dim hasclears As Long

    limit = gnode(h, sizenode(h))
    hasclears = 0
    If MemGetLong(h + TB_ALIMIT) > 0 Then hasclears = 1
    n = gnode(h, 0)
    Do While n < limit
        If isempty(gval(n)) Then
            clearkey n
        Else
            markkey g, n
            If hasclears = 0 Then
                If iscleared(g, gcvalueN(gval(n))) Then hasclears = 1
            End If
        End If
        n = n + ND_SIZE
    Loop
    If MemGetByte(g + GS_GCSTATE) = GCSatomic And hasclears <> 0 Then
        linkgclist_ h, h + TB_GCLIST, g + GS_WEAK
    Else
        linkgclist_ h, h + TB_GCLIST, g + GS_GRAYAGAIN
    End If
End Sub

' lgc.c:484  static int traverseephemeron (global_State *g, Table *h, int inv)
Private Function traverseephemeron(ByVal g As Long, ByVal h As Long, ByVal inv As Long) As Long
    Dim marked As Long
    Dim hasclears As Long
    Dim hasww As Long
    Dim i As Long
    Dim asize As Long
    Dim nsize As Long
    Dim n As Long
    Dim o As Long

    asize = luaH_realasize(h)
    nsize = sizenode(h)
    For i = 0 To asize - 1                     ' traverse array part
        o = MemGetLong(h + TB_ARRAY) + i * TV_SIZE
        If valiswhite(o) Then
            marked = 1
            reallymarkobject g, gcvalue(o)
        End If
    Next i
    For i = 0 To nsize - 1                     ' traverse hash part
        If inv <> 0 Then
            n = gnode(h, nsize - 1 - i)
        Else
            n = gnode(h, i)
        End If
        If isempty(gval(n)) Then
            clearkey n
        ElseIf iscleared(g, gckeyN(n)) Then    ' key is not marked (yet)?
            hasclears = 1                      ' table must be cleared
            If valiswhite(gval(n)) Then hasww = 1
        ElseIf valiswhite(gval(n)) Then        ' value not marked yet?
            marked = 1
            reallymarkobject g, gcvalue(gval(n))
        End If
    Next i
    If MemGetByte(g + GS_GCSTATE) = GCSpropagate Then
        linkgclist_ h, h + TB_GCLIST, g + GS_GRAYAGAIN
    ElseIf hasww <> 0 Then
        linkgclist_ h, h + TB_GCLIST, g + GS_EPHEMERON
    ElseIf hasclears <> 0 Then
        linkgclist_ h, h + TB_GCLIST, g + GS_ALLWEAK
    Else
        genlink g, h
    End If
    traverseephemeron = marked
End Function

' lgc.c:527  static void traversestrongtable (global_State *g, Table *h)
Private Sub traversestrongtable(ByVal g As Long, ByVal h As Long)
    Dim n As Long
    Dim limit As Long
    Dim i As Long
    Dim asize As Long

    asize = luaH_realasize(h)
    For i = 0 To asize - 1                     ' traverse array part
        markvalue g, MemGetLong(h + TB_ARRAY) + i * TV_SIZE
    Next i
    limit = gnode(h, sizenode(h))
    n = gnode(h, 0)
    Do While n < limit
        If isempty(gval(n)) Then
            clearkey n
        Else
            markkey g, n
            markvalue g, gval(n)
        End If
        n = n + ND_SIZE
    Loop
    genlink g, h
End Sub

' lgc.c:546  static lu_mem traversetable (global_State *g, Table *h)
Private Function traversetable(ByVal g As Long, ByVal h As Long) As Long
    Dim mode As Long
    Dim mt As Long
    Dim weakkey As Boolean
    Dim weakvalue As Boolean
    Dim strp As Long

    mt = MemGetLong(h + TB_METATABLE)
    mode = fasttm(MemGetLong(g + GS_MAINTHREAD), mt, TM_MODE)
    markobjectN g, mt
    If mode <> 0 Then
        If ttisshrstring(mode) Then
            strp = getshrstr(tsvalue(mode))
            weakkey = (crt_strchr(strp, Asc("k")) <> 0)
            weakvalue = (crt_strchr(strp, Asc("v")) <> 0)
            If weakkey Or weakvalue Then        ' is really weak?
                If Not weakkey Then
                    traverseweakvalue g, h      ' strong keys
                ElseIf Not weakvalue Then
                    traverseephemeron g, h, 0   ' strong values
                Else
                    linkgclist_ h, h + TB_GCLIST, g + GS_ALLWEAK
                End If
            Else
                traversestrongtable g, h
            End If
        Else
            traversestrongtable g, h
        End If
    Else                                        ' not weak
        traversestrongtable g, h
    End If
    traversetable = 1 + MemGetLong(h + TB_ALIMIT) + 2 * allocsizenode(h)
End Function

' lgc.c:569  static int traverseudata (global_State *g, Udata *u)
Private Function traverseudata(ByVal g As Long, ByVal u As Long) As Long
    Dim i As Long
    Dim n As Long
    markobjectN g, MemGetLong(u + UD_METATABLE)
    n = MemGetUShort(u + UD_NUVALUE)
    For i = 0 To n - 1
        markvalue g, u + UD_UV + i * UD_UV_SIZE
    Next i
    genlink g, u
    traverseudata = 1 + n
End Function

' lgc.c:584  static int traverseproto (global_State *g, Proto *f)
Private Function traverseproto(ByVal g As Long, ByVal f As Long) As Long
    Dim i As Long
    Dim n As Long

    markobjectN g, MemGetLong(f + P_SOURCE)
    n = MemGetLong(f + P_SIZEK)
    For i = 0 To n - 1
        markvalue g, MemGetLong(f + P_K) + i * TV_SIZE
    Next i
    n = MemGetLong(f + P_SIZEUPVALUES)
    For i = 0 To n - 1
        markobjectN g, MemGetLong(MemGetLong(f + P_UPVALUES) + i * UVD_SIZE + UVD_NAME)
    Next i
    n = MemGetLong(f + P_SIZEP)
    For i = 0 To n - 1
        markobjectN g, MemGetLong(MemGetLong(f + P_P) + i * 4)
    Next i
    n = MemGetLong(f + P_SIZELOCVARS)
    For i = 0 To n - 1
        markobjectN g, MemGetLong(MemGetLong(f + P_LOCVARS) + i * LV_SIZE + LV_VARNAME)
    Next i
    traverseproto = 1 + MemGetLong(f + P_SIZEK) + MemGetLong(f + P_SIZEUPVALUES) + _
                    MemGetLong(f + P_SIZEP) + MemGetLong(f + P_SIZELOCVARS)
End Function

' lgc.c:599  static int traverseCclosure (global_State *g, CClosure *cl)
Private Function traverseCclosure(ByVal g As Long, ByVal cl As Long) As Long
    Dim i As Long
    Dim n As Long
    n = MemGetByte(cl + CC_NUPVALUES)
    For i = 0 To n - 1
        markvalue g, cl + CC_UPVALUE + i * TV_SIZE
    Next i
    traverseCclosure = 1 + n
End Function

' lgc.c:610  static int traverseLclosure (global_State *g, LClosure *cl)
Private Function traverseLclosure(ByVal g As Long, ByVal cl As Long) As Long
    Dim i As Long
    Dim n As Long
    markobjectN g, MemGetLong(cl + LC_P)
    n = MemGetByte(cl + LC_NUPVALUES)
    For i = 0 To n - 1
        markobjectN g, MemGetLong(cl + LC_UPVALS + i * 4)
    Next i
    traverseLclosure = 1 + n
End Function

' lgc.c:633  static int traversethread (global_State *g, lua_State *th)
Private Function traversethread(ByVal g As Long, ByVal th As Long) As Long
    Dim uv As Long
    Dim o As Long

    If isold(th) Or MemGetByte(g + GS_GCSTATE) = GCSpropagate Then
        linkgclist_ th, th + LS_GCLIST, g + GS_GRAYAGAIN
    End If
    o = MemGetLong(th + LS_STACK)
    If o = 0 Then
        traversethread = 1                       ' stack not fully built yet
        Exit Function
    End If
    Do While o < MemGetLong(th + LS_TOP)        ' mark live elements in the stack
        markvalue g, s2v(o)
        o = o + SV_SIZE
    Loop
    uv = MemGetLong(th + LS_OPENUPVAL)
    Do While uv <> 0                             ' open upvalues are uncollectable
        markobject g, uv
        uv = MemGetLong(uv + UV_OPEN_NEXT)
    Loop
    If MemGetByte(g + GS_GCSTATE) = GCSatomic Then   ' final traversal?
        If MemGetByte(g + GS_GCEMERGENCY) = 0 Then luaD_shrinkstack th
        o = MemGetLong(th + LS_TOP)
        Do While o < MemGetLong(th + LS_STACK_LAST) + EXTRA_STACK * SV_SIZE
            setnilvalue s2v(o)                   ' clear dead stack slice
            o = o + SV_SIZE
        Loop
        If (Not isintwups(th)) And MemGetLong(th + LS_OPENUPVAL) <> 0 Then
            MemPutLong th + LS_TWUPS, MemGetLong(g + GS_TWUPS)
            MemPutLong g + GS_TWUPS, th
        End If
    End If
    traversethread = 1 + (MemGetLong(th + LS_STACK_LAST) - MemGetLong(th + LS_STACK)) \ SV_SIZE
End Function

' lgc.c:664  static lu_mem propagatemark (global_State *g)
Private Function propagatemark(ByVal g As Long) As Long
    Dim o As Long

    o = MemGetLong(g + GS_GRAY)
    nw2black o
    MemPutLong g + GS_GRAY, MemGetLong(getgclist(o))
    Select Case MemGetByte(o + GC_TT)
        Case LUA_VTABLE:    propagatemark = traversetable(g, o)
        Case LUA_VUSERDATA: propagatemark = traverseudata(g, o)
        Case LUA_VLCL:      propagatemark = traverseLclosure(g, o)
        Case LUA_VCCL:      propagatemark = traverseCclosure(g, o)
        Case LUA_VPROTO:    propagatemark = traverseproto(g, o)
        Case LUA_VTHREAD:   propagatemark = traversethread(g, o)
        Case Else:          propagatemark = 0
    End Select
End Function

' lgc.c:681  static lu_mem propagateall (global_State *g)
Private Function propagateall(ByVal g As Long) As Long
    Dim tot As Long
    Do While MemGetLong(g + GS_GRAY) <> 0
        tot = tot + propagatemark(g)
    Loop
    propagateall = tot
End Function

' lgc.c:696  static void convergeephemerons (global_State *g)
Private Sub convergeephemerons(ByVal g As Long)
    Dim changed As Long
    Dim dir As Long
    Dim w As Long
    Dim nxt As Long

    dir = 0
    Do
        nxt = MemGetLong(g + GS_EPHEMERON)      ' get ephemeron list
        MemPutLong g + GS_EPHEMERON, 0          ' tables may return to this list
        changed = 0
        Do While nxt <> 0
            w = nxt
            nxt = MemGetLong(w + TB_GCLIST)     ' list is rebuilt during loop
            nw2black w                          ' out of the list (for now)
            If traverseephemeron(g, w, dir) <> 0 Then
                propagateall g                  ' propagate changes
                changed = 1
            End If
        Loop
        If dir = 0 Then dir = 1 Else dir = 0    ' invert direction next time
    Loop While changed <> 0
End Sub

'================================================================================
' Sweep functions
'================================================================================

' lgc.c:730  static void clearbykeys (global_State *g, GCObject *l)
Private Sub clearbykeys(ByVal g As Long, ByVal l As Long)
    Dim h As Long
    Dim limit As Long
    Dim n As Long

    Do While l <> 0
        h = l
        limit = gnode(h, sizenode(h))
        n = gnode(h, 0)
        Do While n < limit
            If iscleared(g, gckeyN(n)) Then setempty gval(n)
            If isempty(gval(n)) Then clearkey n
            n = n + ND_SIZE
        Loop
        l = MemGetLong(h + TB_GCLIST)
    Loop
End Sub

' lgc.c:749  static void clearbyvalues (global_State *g, GCObject *l, GCObject *f)
Private Sub clearbyvalues(ByVal g As Long, ByVal l As Long, ByVal f As Long)
    Dim h As Long
    Dim n As Long
    Dim limit As Long
    Dim i As Long
    Dim asize As Long
    Dim o As Long

    Do While l <> f
        h = l
        limit = gnode(h, sizenode(h))
        asize = luaH_realasize(h)
        For i = 0 To asize - 1
            o = MemGetLong(h + TB_ARRAY) + i * TV_SIZE
            If iscleared(g, gcvalueN(o)) Then setempty o
        Next i
        n = gnode(h, 0)
        Do While n < limit
            If iscleared(g, gcvalueN(gval(n))) Then setempty gval(n)
            If isempty(gval(n)) Then clearkey n
            n = n + ND_SIZE
        Loop
        l = MemGetLong(h + TB_GCLIST)
    Loop
End Sub

' lgc.c:770  static void freeupval (lua_State *L, UpVal *uv)
Private Sub freeupval(ByVal L As Long, ByVal uv As Long)
    If upisopen(uv) Then luaF_unlinkupval uv
    luaM_free L, uv, UV_SIZE
End Sub

' #define sizelstring(l) (offsetof(TString, contents) + (l) + 1)
Private Function sizelstring(ByVal slen As Long) As Long
    sizelstring = TS_CONTENTS + slen + 1
End Function

' lgc.c:777  static void freeobj (lua_State *L, GCObject *o)
Private Sub freeobj(ByVal L As Long, ByVal o As Long)
    Dim n As Long
    Dim ts As Long

    Select Case MemGetByte(o + GC_TT)
        Case LUA_VPROTO
            luaF_freeproto L, o
        Case LUA_VUPVAL
            freeupval L, o
        Case LUA_VLCL
            luaM_freemem L, o, sizeLclosure(MemGetByte(o + LC_NUPVALUES))
        Case LUA_VCCL
            luaM_freemem L, o, sizeCclosure(MemGetByte(o + CC_NUPVALUES))
        Case LUA_VTABLE
            luaH_free L, o
        Case LUA_VTHREAD
            luaE_freethread L, o
        Case LUA_VUSERDATA
            luaM_freemem L, o, sizeudata(MemGetUShort(o + UD_NUVALUE), MemGetLong(o + UD_LEN))
        Case LUA_VSHRSTR
            ts = o
            luaS_remove L, ts                      ' remove it from hash table
            luaM_freemem L, ts, sizelstring(MemGetByte(ts + TS_SHRLEN))
        Case LUA_VLNGSTR
            ts = o
            luaM_freemem L, ts, sizelstring(MemGetLong(ts + TS_U))
        Case Else
            ' lua_assert(0)
    End Select
End Sub

' lgc.c:834  static GCObject **sweeplist (lua_State *L, GCObject **p,
'                                    int countin, int *countout)
Private Function sweeplist(ByVal L As Long, ByVal p As Long, ByVal countin As Long, _
                           ByVal countout As Long) As Long
    Dim g As Long
    Dim ow As Long
    Dim i As Long
    Dim white As Long
    Dim curr As Long
    Dim marked As Long

    g = G_(L)
    ow = otherwhite(g)
    white = luaC_white(g)                          ' current white
    i = 0
    Do While MemGetLong(p) <> 0 And i < countin
        curr = MemGetLong(p)
        marked = MemGetByte(curr + GC_MARKED)
        If isdeadm(ow, marked) Then                ' is 'curr' dead?
            MemPutLong p, MemGetLong(curr + GC_NEXT)  ' remove 'curr' from list
            freeobj L, curr                        ' erase 'curr'
        Else
            MemPutByte curr + GC_MARKED, (marked And Not MASKGCBITS) Or white
            p = curr + GC_NEXT                     ' go to next element
        End If
        i = i + 1
    Loop
    If countout <> 0 Then MemPutLong countout, i
    If MemGetLong(p) = 0 Then
        sweeplist = 0
    Else
        sweeplist = p
    End If
End Function

' lgc.c:861  static GCObject **sweeptolive (lua_State *L, GCObject **p)
Private Function sweeptolive(ByVal L As Long, ByVal p As Long) As Long
    Dim old As Long
    old = p
    Do
        p = sweeplist(L, p, 1, 0)
    Loop While p = old
    sweeptolive = p
End Function

'================================================================================
' Finalization
'================================================================================

' lgc.c:881  static void checkSizes (lua_State *L, global_State *g)
Private Sub checkSizes(ByVal L As Long, ByVal g As Long)
    Dim olddebt As Long
    If MemGetByte(g + GS_GCEMERGENCY) = 0 Then
        If MemGetLong(g + GS_STRT_NUSE) < MemGetLong(g + GS_STRT_SIZE) \ 4 Then
            olddebt = MemGetLong(g + GS_GCDEBT)
            luaS_resize L, MemGetLong(g + GS_STRT_SIZE) \ 2
            MemPutLong g + GS_GCESTIMATE, MemGetLong(g + GS_GCESTIMATE) + _
                       (MemGetLong(g + GS_GCDEBT) - olddebt)
        End If
    End If
End Sub

' lgc.c:896  static GCObject *udata2finalize (global_State *g)
Private Function udata2finalize(ByVal g As Long) As Long
    Dim o As Long
    o = MemGetLong(g + GS_TOBEFNZ)                 ' get first element
    MemPutLong g + GS_TOBEFNZ, MemGetLong(o + GC_NEXT)
    MemPutLong o + GC_NEXT, MemGetLong(g + GS_ALLGC)
    MemPutLong g + GS_ALLGC, o
    MemPutByte o + GC_MARKED, MemGetByte(o + GC_MARKED) And Not Pow2(FINALIZEDBIT)
    If issweepphase(g) Then
        makewhite g, o                             ' "sweep" object
    ElseIf getage(o) = G_OLD1 Then
        MemPutLong g + GS_FIRSTOLD1, o             ' first OLD1 object in the list
    End If
    udata2finalize = o
End Function

' lgc.c:911  static void dothecall (lua_State *L, void *ud)
Private Sub dothecallPfunc(ByVal L As Long, ByVal ud As Long)
    luaD_callnoyield L, MemGetLong(L + LS_TOP) - 2 * SV_SIZE, 0
End Sub

' lobject.h  #define setgcovalue(L,obj,x)
' Sets the value to the object and its tag to ctb(x->tt), i.e. the tag of the
' object's actual type (table, userdata, ...), not always LUA_VUSERDATA.
Private Sub setgcovalue(ByVal pv As Long, ByVal o As Long)
    MemPutLong pv + TV_VALUE, o
    MemPutByte pv + TV_TT, ctb(MemGetByte(o + GC_TT))
End Sub

' lgc.c:917  static void GCTM (lua_State *L)
Private Sub GCTM(ByVal L As Long)
    Dim g As Long
    Dim tm As Long
    Dim v(0 To TV_SIZE - 1) As Byte
    Dim ci As Long
    Dim cs As Long
    Dim status As Long
    Dim oldah As Long
    Dim oldgcstp As Long
    Dim top As Long
    Dim wherePtr As Long

    g = G_(L)
    setgcovalue VarPtr(v(0)), udata2finalize(g)
    tm = luaT_gettmbyobj(L, VarPtr(v(0)), TM_GC)
    If Not ttisnil(tm) Then                        ' is there a finalizer?
        oldah = MemGetByte(L + LS_ALLOWHOOK)
        oldgcstp = MemGetByte(g + GS_GCSTP)
        MemPutByte g + GS_GCSTP, oldgcstp Or GCSTPGC    ' avoid GC steps
        MemPutByte L + LS_ALLOWHOOK, 0             ' stop debug hooks
        top = MemGetLong(L + LS_TOP)
        setobj2s L, top, tm                        ' push finalizer...
        setobj2s L, top + SV_SIZE, VarPtr(v(0))    ' ... and its argument
        MemPutLong L + LS_TOP, top + 2 * SV_SIZE
        ci = MemGetLong(L + LS_CI)
        cs = MemGetUShort(ci + CI_CALLSTATUS)
        MemPutUShort ci + CI_CALLSTATUS, cs Or CIST_FIN
        status = luaD_pcall(L, FnPtr(AddressOf dothecallPfunc), 0, _
                            top - MemGetLong(L + LS_STACK), 0)
        ci = MemGetLong(L + LS_CI)
        cs = MemGetUShort(ci + CI_CALLSTATUS)
        MemPutUShort ci + CI_CALLSTATUS, cs And Not CIST_FIN
        MemPutByte L + LS_ALLOWHOOK, oldah         ' restore hooks
        MemPutByte g + GS_GCSTP, oldgcstp          ' restore state
        If status <> LUA_OK Then                   ' error while running __gc?
            wherePtr = AllocCStringA("__gc")
            luaE_warnerror L, wherePtr
            MemFree wherePtr
            MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) - SV_SIZE  ' pop error
        End If
    End If
End Sub

' lgc.c:948  static int runafewfinalizers (lua_State *L, int n)
Private Function runafewfinalizers(ByVal L As Long, ByVal n As Long) As Long
    Dim g As Long
    Dim i As Long
    g = G_(L)
    Do While i < n And MemGetLong(g + GS_TOBEFNZ) <> 0
        GCTM L                                     ' call one finalizer
        i = i + 1
    Loop
    runafewfinalizers = i
End Function

' lgc.c:960  static void callallpendingfinalizers (lua_State *L)
Private Sub callallpendingfinalizers(ByVal L As Long)
    Dim g As Long
    g = G_(L)
    Do While MemGetLong(g + GS_TOBEFNZ) <> 0
        GCTM L
    Loop
End Sub

' lgc.c:970  static GCObject **findlast (GCObject **p)
Private Function findlast(ByVal p As Long) As Long
    Do While MemGetLong(p) <> 0
        p = MemGetLong(p) + GC_NEXT
    Loop
    findlast = p
End Function

' lgc.c:984  static void separatetobefnz (global_State *g, int all)
Private Sub separatetobefnz(ByVal g As Long, ByVal all As Long)
    Dim curr As Long
    Dim p As Long
    Dim lastnext As Long

    p = g + GS_FINOBJ
    lastnext = findlast(g + GS_TOBEFNZ)
    Do
        curr = MemGetLong(p)
        If curr = MemGetLong(g + GS_FINOBJOLD1) Then Exit Do
        If (Not iswhite(curr)) And all = 0 Then    ' not being collected?
            p = curr + GC_NEXT                     ' don't bother with it
        Else
            If curr = MemGetLong(g + GS_FINOBJSUR) Then
                MemPutLong g + GS_FINOBJSUR, MemGetLong(curr + GC_NEXT)
            End If
            MemPutLong p, MemGetLong(curr + GC_NEXT)          ' remove 'curr'
            MemPutLong curr + GC_NEXT, MemGetLong(lastnext)   ' link at end
            MemPutLong lastnext, curr
            lastnext = curr + GC_NEXT
        End If
    Loop
End Sub

' lgc.c:1007  static void checkpointer (GCObject **p, GCObject *o)
Private Sub checkpointer(ByVal p As Long, ByVal o As Long)
    If MemGetLong(p) = o Then MemPutLong p, MemGetLong(o + GC_NEXT)
End Sub

' lgc.c:1017  static void correctpointers (global_State *g, GCObject *o)
Private Sub correctpointers(ByVal g As Long, ByVal o As Long)
    checkpointer g + GS_SURVIVAL, o
    checkpointer g + GS_OLD1, o
    checkpointer g + GS_REALLYOLD, o
    checkpointer g + GS_FIRSTOLD1, o
End Sub

' lgc.c:1029  void luaC_checkfinalizer (lua_State *L, GCObject *o, Table *mt)
Public Sub luaC_checkfinalizer(ByVal L As Long, ByVal o As Long, ByVal mt As Long)
    Dim g As Long
    Dim tm As Long
    Dim p As Long

    g = G_(L)
    If tofinalize(o) Then Exit Sub                 ' already marked
    tm = fasttm(L, mt, TM_GC)
    If tm = 0 Then Exit Sub                        ' no finalizer
    If ttisnil(tm) Then Exit Sub                   ' no finalizer
    If (MemGetByte(g + GS_GCSTP) And GCSTPCLS) <> 0 Then Exit Sub

    If issweepphase(g) Then
        makewhite g, o                             ' "sweep" object 'o'
        If MemGetLong(g + GS_SWEEPGC) = o Then     ' should not remove sweepgc
            MemPutLong g + GS_SWEEPGC, sweeptolive(L, MemGetLong(g + GS_SWEEPGC))
        End If
    Else
        correctpointers g, o
    End If
    p = g + GS_ALLGC                               ' search for pointer to 'o'
    Do While MemGetLong(p) <> o
        p = MemGetLong(p) + GC_NEXT
    Loop
    MemPutLong p, MemGetLong(o + GC_NEXT)          ' remove 'o' from allgc
    MemPutLong o + GC_NEXT, MemGetLong(g + GS_FINOBJ)
    MemPutLong g + GS_FINOBJ, o                    ' link it in finobj
    MemPutByte o + GC_MARKED, MemGetByte(o + GC_MARKED) Or Pow2(FINALIZEDBIT)
End Sub

'================================================================================
' Generational collector
'================================================================================

' lgc.c:1069  static void setpause (global_State *g)
Private Sub setpause(ByVal g As Long)
    Dim pause As Long
    Dim estimate As Long
    Dim threshold As Long
    Dim debt As Long

    pause = getgcparam(MemGetByte(g + GS_GCPAUSE))
    estimate = MemGetLong(g + GS_GCESTIMATE) \ PAUSEADJ
    If estimate <= 0 Then estimate = 1             ' cannot be zero in practice
    If pause < MAX_LMEM \ estimate Then
        threshold = estimate * pause               ' no overflow
    Else
        threshold = MAX_LMEM                       ' overflow; truncate
    End If
    debt = gettotalbytes(g) - threshold
    If debt > 0 Then debt = 0
    luaE_setdebt g, debt
End Sub

' lgc.c:1089  static void sweep2old (lua_State *L, GCObject **p)
Private Sub sweep2old(ByVal L As Long, ByVal p As Long)
    Dim g As Long
    Dim curr As Long
    Dim th As Long

    g = G_(L)
    Do
        curr = MemGetLong(p)
        If curr = 0 Then Exit Do
        If iswhite(curr) Then                      ' is 'curr' dead?
            MemPutLong p, MemGetLong(curr + GC_NEXT)
            freeobj L, curr                        ' erase 'curr'
        Else                                       ' all survivors become old
            setage curr, G_OLD
            If MemGetByte(curr + GC_TT) = LUA_VTHREAD Then
                th = curr
                linkgclist_ th, th + LS_GCLIST, g + GS_GRAYAGAIN
            ElseIf MemGetByte(curr + GC_TT) = LUA_VUPVAL Then
                If upisopen(curr) Then
                    set2gray curr                  ' open upvalues are always gray
                Else
                    nw2black curr
                End If
            Else
                nw2black curr                      ' everything else is black
            End If
            p = curr + GC_NEXT                     ' go to next element
        End If
    Loop
End Sub

' lgc.c:1125  static GCObject **sweepgen (lua_State *L, global_State *g,
'                                     GCObject **p, GCObject *limit,
'                                     GCObject **pfirstold1)
Private Function sweepgen(ByVal L As Long, ByVal g As Long, ByVal p As Long, _
                          ByVal limit As Long, ByVal pfirstold1 As Long) As Long
    Dim nextage(0 To 6) As Long
    Dim white As Long
    Dim curr As Long
    Dim marked As Long

    nextage(G_NEW) = G_SURVIVAL
    nextage(G_SURVIVAL) = G_OLD1
    nextage(G_OLD0) = G_OLD1
    nextage(G_OLD1) = G_OLD
    nextage(G_OLD) = G_OLD
    nextage(G_TOUCHED1) = G_TOUCHED1
    nextage(G_TOUCHED2) = G_TOUCHED2

    white = luaC_white(g)
    Do
        curr = MemGetLong(p)
        If curr = limit Then Exit Do
        If iswhite(curr) Then                      ' is 'curr' dead?
            MemPutLong p, MemGetLong(curr + GC_NEXT)
            freeobj L, curr                        ' erase 'curr'
        Else                                       ' correct mark and age
            If getage(curr) = G_NEW Then           ' new objects go back to white
                marked = MemGetByte(curr + GC_MARKED) And Not MASKGCBITS
                MemPutByte curr + GC_MARKED, marked Or G_SURVIVAL Or white
            Else                                   ' all other objects will be old
                setage curr, nextage(getage(curr))
                If getage(curr) = G_OLD1 Then
                    If MemGetLong(pfirstold1) = 0 Then MemPutLong pfirstold1, curr
                End If
            End If
            p = curr + GC_NEXT                     ' go to next element
        End If
    Loop
    sweepgen = p
End Function

' lgc.c:1166  static void whitelist (global_State *g, GCObject *p)
Private Sub whitelist(ByVal g As Long, ByVal p As Long)
    Dim white As Long
    white = luaC_white(g)
    Do While p <> 0
        MemPutByte p + GC_MARKED, (MemGetByte(p + GC_MARKED) And Not MASKGCBITS) Or white
        p = MemGetLong(p + GC_NEXT)
    Loop
End Sub

' lgc.c:1182  static GCObject **correctgraylist (GCObject **p)
Private Function correctgraylist(ByVal p As Long) As Long
    Dim curr As Long
    Dim nxt As Long
    Dim removeIt As Boolean

    Do
        curr = MemGetLong(p)
        If curr = 0 Then Exit Do
        nxt = getgclist(curr)
        removeIt = False
        If iswhite(curr) Then
            removeIt = True                        ' remove all white objects
        ElseIf getage(curr) = G_TOUCHED1 Then      ' touched in this cycle?
            nw2black curr                          ' make it black, for next barrier
            changeage curr, G_TOUCHED1, G_TOUCHED2
        ElseIf MemGetByte(curr + GC_TT) = LUA_VTHREAD Then
            removeIt = False                       ' keep non-white threads
        Else                                       ' everything else is removed
            If getage(curr) = G_TOUCHED2 Then changeage curr, G_TOUCHED2, G_OLD
            nw2black curr                          ' make object black (to be removed)
            removeIt = True
        End If
        If removeIt Then
            MemPutLong p, MemGetLong(nxt)          ' *p = *next
        Else
            p = nxt                                ' p = next
        End If
    Loop
    correctgraylist = p
End Function

' lgc.c:1215  static void correctgraylists (global_State *g)
Private Sub correctgraylists(ByVal g As Long)
    Dim list As Long
    list = correctgraylist(g + GS_GRAYAGAIN)
    MemPutLong list, MemGetLong(g + GS_WEAK)
    MemPutLong g + GS_WEAK, 0
    list = correctgraylist(list)
    MemPutLong list, MemGetLong(g + GS_ALLWEAK)
    MemPutLong g + GS_ALLWEAK, 0
    list = correctgraylist(list)
    MemPutLong list, MemGetLong(g + GS_EPHEMERON)
    MemPutLong g + GS_EPHEMERON, 0
    correctgraylist list
End Sub

' lgc.c:1231  static void markold (global_State *g, GCObject *from, GCObject *to)
Private Sub markold(ByVal g As Long, ByVal fromObj As Long, ByVal toObj As Long)
    Dim p As Long
    p = fromObj
    Do While p <> toObj
        If getage(p) = G_OLD1 Then
            changeage p, G_OLD1, G_OLD             ' now they are old
            If isblack(p) Then reallymarkobject g, p
        End If
        p = MemGetLong(p + GC_NEXT)
    Loop
End Sub

' lgc.c:1247  static void finishgencycle (lua_State *L, global_State *g)
Private Sub finishgencycle(ByVal L As Long, ByVal g As Long)
    correctgraylists g
    checkSizes L, g
    MemPutByte g + GS_GCSTATE, GCSpropagate       ' skip restart
    If MemGetByte(g + GS_GCEMERGENCY) = 0 Then callallpendingfinalizers L
End Sub

' lgc.c:1261  static void youngcollection (lua_State *L, global_State *g)
Private Sub youngcollection(ByVal L As Long, ByVal g As Long)
    Dim psurvival As Long
    Dim dummy As Long
    Dim pfirstold1 As Long

    pfirstold1 = g + GS_FIRSTOLD1
    If MemGetLong(g + GS_FIRSTOLD1) <> 0 Then
        markold g, MemGetLong(g + GS_FIRSTOLD1), MemGetLong(g + GS_REALLYOLD)
        MemPutLong g + GS_FIRSTOLD1, 0             ' no more OLD1 objects (for now)
    End If
    markold g, MemGetLong(g + GS_FINOBJ), MemGetLong(g + GS_FINOBJROLD)
    markold g, MemGetLong(g + GS_TOBEFNZ), 0
    atomic L

    ' sweep nursery and get a pointer to its last live element
    MemPutByte g + GS_GCSTATE, GCSswpallgc
    psurvival = sweepgen(L, g, g + GS_ALLGC, MemGetLong(g + GS_SURVIVAL), pfirstold1)
    sweepgen L, g, psurvival, MemGetLong(g + GS_OLD1), pfirstold1
    MemPutLong g + GS_REALLYOLD, MemGetLong(g + GS_OLD1)
    MemPutLong g + GS_OLD1, MemGetLong(psurvival)  ' survival survivals are old
    MemPutLong g + GS_SURVIVAL, MemGetLong(g + GS_ALLGC)

    ' repeat for 'finobj' lists
    dummy = 0                                      ' no firstold1 optimization
    psurvival = sweepgen(L, g, g + GS_FINOBJ, MemGetLong(g + GS_FINOBJSUR), VarPtr(dummy))
    sweepgen L, g, psurvival, MemGetLong(g + GS_FINOBJOLD1), VarPtr(dummy)
    MemPutLong g + GS_FINOBJROLD, MemGetLong(g + GS_FINOBJOLD1)
    MemPutLong g + GS_FINOBJOLD1, MemGetLong(psurvival)
    MemPutLong g + GS_FINOBJSUR, MemGetLong(g + GS_FINOBJ)

    sweepgen L, g, g + GS_TOBEFNZ, 0, VarPtr(dummy)
    finishgencycle L, g
End Sub

' lgc.c:1302  static void atomic2gen (lua_State *L, global_State *g)
Private Sub atomic2gen(ByVal L As Long, ByVal g As Long)
    cleargraylists g
    MemPutByte g + GS_GCSTATE, GCSswpallgc
    sweep2old L, g + GS_ALLGC
    MemPutLong g + GS_REALLYOLD, MemGetLong(g + GS_ALLGC)
    MemPutLong g + GS_OLD1, MemGetLong(g + GS_ALLGC)
    MemPutLong g + GS_SURVIVAL, MemGetLong(g + GS_ALLGC)
    MemPutLong g + GS_FIRSTOLD1, 0                 ' no OLD1 objects anywhere

    sweep2old L, g + GS_FINOBJ
    MemPutLong g + GS_FINOBJROLD, MemGetLong(g + GS_FINOBJ)
    MemPutLong g + GS_FINOBJOLD1, MemGetLong(g + GS_FINOBJ)
    MemPutLong g + GS_FINOBJSUR, MemGetLong(g + GS_FINOBJ)

    sweep2old L, g + GS_TOBEFNZ

    MemPutByte g + GS_GCKIND, KGC_GEN
    MemPutLong g + GS_LASTATOMIC, 0
    MemPutLong g + GS_GCESTIMATE, gettotalbytes(g) ' base for memory control
    finishgencycle L, g
End Sub

' lgc.c:1328  static void setminordebt (global_State *g)
Private Sub setminordebt(ByVal g As Long)
    luaE_setdebt g, -((gettotalbytes(g) \ 100) * MemGetByte(g + GS_GENMINORMUL))
End Sub

' lgc.c:1339  static lu_mem entergen (lua_State *L, global_State *g)
Private Function entergen(ByVal L As Long, ByVal g As Long) As Long
    Dim numobjs As Long
    luaC_runtilstate L, Pow2(GCSpause)             ' prepare to start a new cycle
    luaC_runtilstate L, Pow2(GCSpropagate)         ' start new cycle
    numobjs = atomic(L)                            ' propagate all and atomic stuff
    atomic2gen L, g
    setminordebt g                                ' debt for next minor cycle
    entergen = numobjs
End Function

' lgc.c:1355  static void enterinc (global_State *g)
Private Sub enterinc(ByVal g As Long)
    whitelist g, MemGetLong(g + GS_ALLGC)
    MemPutLong g + GS_REALLYOLD, 0
    MemPutLong g + GS_OLD1, 0
    MemPutLong g + GS_SURVIVAL, 0
    whitelist g, MemGetLong(g + GS_FINOBJ)
    whitelist g, MemGetLong(g + GS_TOBEFNZ)
    MemPutLong g + GS_FINOBJROLD, 0
    MemPutLong g + GS_FINOBJOLD1, 0
    MemPutLong g + GS_FINOBJSUR, 0
    MemPutByte g + GS_GCSTATE, GCSpause
    MemPutByte g + GS_GCKIND, KGC_INC
    MemPutLong g + GS_LASTATOMIC, 0
End Sub

' lgc.c:1370  void luaC_changemode (lua_State *L, int newmode)
Public Sub luaC_changemode(ByVal L As Long, ByVal newmode As Long)
    Dim g As Long
    g = G_(L)
    If newmode <> MemGetByte(g + GS_GCKIND) Then
        If newmode = KGC_GEN Then
            entergen L, g                          ' entering generational mode
        Else
            enterinc g                             ' entering incremental mode
        End If
    End If
    MemPutLong g + GS_LASTATOMIC, 0
End Sub

' lgc.c:1385  static lu_mem fullgen (lua_State *L, global_State *g)
Private Function fullgen(ByVal L As Long, ByVal g As Long) As Long
    enterinc g
    fullgen = entergen(L, g)
End Function

' lgc.c:1412  static void stepgenfull (lua_State *L, global_State *g)
Private Sub stepgenfull(ByVal L As Long, ByVal g As Long)
    Dim newatomic As Long
    Dim lastatomic As Long

    lastatomic = MemGetLong(g + GS_LASTATOMIC)
    If MemGetByte(g + GS_GCKIND) = KGC_GEN Then enterinc g
    luaC_runtilstate L, Pow2(GCSpropagate)         ' start new cycle
    newatomic = atomic(L)                          ' mark everybody
    If newatomic < lastatomic + U32Shr(lastatomic, 3) Then   ' good collection?
        atomic2gen L, g
        setminordebt g
    Else                                           ' another bad collection
        MemPutLong g + GS_GCESTIMATE, gettotalbytes(g)  ' first estimate
        entersweep L
        luaC_runtilstate L, Pow2(GCSpause)         ' finish collection
        setpause g
        MemPutLong g + GS_LASTATOMIC, newatomic
    End If
End Sub

' lgc.c:1452  static void genstep (lua_State *L, global_State *g)
Private Sub genstep(ByVal L As Long, ByVal g As Long)
    Dim majorbase As Long
    Dim majorinc As Long
    Dim numobjs As Long

    If MemGetLong(g + GS_LASTATOMIC) <> 0 Then     ' last collection was bad?
        stepgenfull L, g                           ' do a full step
    Else
        majorbase = MemGetLong(g + GS_GCESTIMATE)  ' memory after last major
        majorinc = (majorbase \ 100) * getgcparam(MemGetByte(g + GS_GENMAJORMUL))
        If MemGetLong(g + GS_GCDEBT) > 0 And gettotalbytes(g) > majorbase + majorinc Then
            numobjs = fullgen(L, g)                ' do a major collection
            If gettotalbytes(g) < majorbase + (majorinc \ 2) Then
                ' collected enough; keep doing minor collections
            Else                                   ' bad collection
                MemPutLong g + GS_LASTATOMIC, numobjs
                setpause g                         ' long wait for next major cycle
            End If
        Else                                       ' regular case; minor collection
            youngcollection L, g
            setminordebt g
            MemPutLong g + GS_GCESTIMATE, majorbase  ' preserve base value
        End If
    End If
End Sub

'================================================================================
' GC control
'================================================================================

' lgc.c:1496  static void entersweep (lua_State *L)
Private Sub entersweep(ByVal L As Long)
    Dim g As Long
    g = G_(L)
    MemPutByte g + GS_GCSTATE, GCSswpallgc
    MemPutLong g + GS_SWEEPGC, sweeptolive(L, g + GS_ALLGC)
End Sub

' lgc.c:1508  static void deletelist (lua_State *L, GCObject *p, GCObject *limit)
Private Sub deletelist(ByVal L As Long, ByVal p As Long, ByVal limit As Long)
    Dim nxt As Long
    Do While p <> limit
        nxt = MemGetLong(p + GC_NEXT)
        freeobj L, p
        p = nxt
    Loop
End Sub

' lgc.c:1521  void luaC_freeallobjects (lua_State *L)
Public Sub luaC_freeallobjects(ByVal L As Long)
    Dim g As Long
    g = G_(L)
    MemPutByte g + GS_GCSTP, GCSTPCLS             ' no extra finalizers after here
    luaC_changemode L, KGC_INC
    separatetobefnz g, 1                           ' separate all with finalizers
    callallpendingfinalizers L
    deletelist L, MemGetLong(g + GS_ALLGC), MemGetLong(g + GS_MAINTHREAD)
    deletelist L, MemGetLong(g + GS_FIXEDGC), 0    ' collect fixed objects
End Sub

' lgc.c:1535  static lu_mem atomic (lua_State *L)
Private Function atomic(ByVal L As Long) As Long
    Dim g As Long
    Dim work As Long
    Dim origweak As Long
    Dim origall As Long
    Dim grayagainSave As Long

    g = G_(L)
    grayagainSave = MemGetLong(g + GS_GRAYAGAIN)   ' save original list
    MemPutLong g + GS_GRAYAGAIN, 0
    MemPutByte g + GS_GCSTATE, GCSatomic
    markobject g, L                                ' mark running thread
    markvalue g, g + GS_L_REGISTRY                 ' registry may be changed by API
    markmt g                                       ' mark global metatables
    work = work + propagateall(g)                  ' empties 'gray' list
    work = work + remarkupvals(g)                  ' remark occasional upvalues
    work = work + propagateall(g)                  ' propagate changes
    MemPutLong g + GS_GRAY, grayagainSave
    work = work + propagateall(g)                  ' traverse 'grayagain' list
    convergeephemerons g
    ' at this point, all strongly accessible objects are marked.
    ' Clear values from weak tables, before checking finalizers
    clearbyvalues g, MemGetLong(g + GS_WEAK), 0
    clearbyvalues g, MemGetLong(g + GS_ALLWEAK), 0
    origweak = MemGetLong(g + GS_WEAK)
    origall = MemGetLong(g + GS_ALLWEAK)
    separatetobefnz g, 0                           ' separate objects to be finalized
    work = work + markbeingfnz(g)                  ' mark objects to be finalized
    work = work + propagateall(g)                  ' remark, to propagate resurrection
    convergeephemerons g
    ' at this point, all resurrected objects are marked.
    clearbykeys g, MemGetLong(g + GS_EPHEMERON)    ' clear keys from ephemerons
    clearbykeys g, MemGetLong(g + GS_ALLWEAK)      ' clear keys from allweak tables
    clearbyvalues g, MemGetLong(g + GS_WEAK), origweak
    clearbyvalues g, MemGetLong(g + GS_ALLWEAK), origall
    luaS_clearcache g
    MemPutByte g + GS_CURRENTWHITE, otherwhite(g)  ' flip current white
    atomic = work                                  ' estimate of slots marked
End Function

' lgc.c:1578  static int sweepstep (lua_State *L, global_State *g,
'                                 int nextstate, GCObject **nextlist)
Private Function sweepstep(ByVal L As Long, ByVal g As Long, _
                           ByVal nextstate As Long, ByVal nextlist As Long) As Long
    Dim olddebt As Long
    Dim count As Long

    If MemGetLong(g + GS_SWEEPGC) <> 0 Then
        olddebt = MemGetLong(g + GS_GCDEBT)
        MemPutLong g + GS_SWEEPGC, _
                   sweeplist(L, MemGetLong(g + GS_SWEEPGC), GCSWEEPMAX, VarPtr(count))
        MemPutLong g + GS_GCESTIMATE, MemGetLong(g + GS_GCESTIMATE) + _
                   (MemGetLong(g + GS_GCDEBT) - olddebt)   ' update estimate
        sweepstep = count
    Else                                           ' enter next state
        MemPutByte g + GS_GCSTATE, nextstate
        MemPutLong g + GS_SWEEPGC, nextlist
        sweepstep = 0                              ' no work done
    End If
End Function

' lgc.c:1595  static lu_mem singlestep (lua_State *L)
Private Function singlestep(ByVal L As Long) As Long
    Dim g As Long
    Dim work As Long

    g = G_(L)
    MemPutByte g + GS_GCSTOPEM, 1                  ' no emergency collections
    Select Case MemGetByte(g + GS_GCSTATE)
        Case GCSpause
            restartcollection g
            MemPutByte g + GS_GCSTATE, GCSpropagate
            work = 1
        Case GCSpropagate
            If MemGetLong(g + GS_GRAY) = 0 Then    ' no more gray objects?
                MemPutByte g + GS_GCSTATE, GCSenteratomic
                work = 0
            Else
                work = propagatemark(g)            ' traverse one gray object
            End If
        Case GCSenteratomic
            work = atomic(L)                       ' work traversed by 'atomic'
            entersweep L
            MemPutLong g + GS_GCESTIMATE, gettotalbytes(g)  ' first estimate
        Case GCSswpallgc                           ' sweep "regular" objects
            work = sweepstep(L, g, GCSswpfinobj, g + GS_FINOBJ)
        Case GCSswpfinobj                         ' sweep objects with finalizers
            work = sweepstep(L, g, GCSswptobefnz, g + GS_TOBEFNZ)
        Case GCSswptobefnz                        ' sweep objects to be finalized
            work = sweepstep(L, g, GCSswpend, 0)
        Case GCSswpend                            ' finish sweeps
            checkSizes L, g
            MemPutByte g + GS_GCSTATE, GCScallfin
            work = 0
        Case GCScallfin                           ' call remaining finalizers
            If MemGetLong(g + GS_TOBEFNZ) <> 0 And MemGetByte(g + GS_GCEMERGENCY) = 0 Then
                MemPutByte g + GS_GCSTOPEM, 0      ' ok collections during finalizers
                work = runafewfinalizers(L, GCFINMAX) * GCFINALIZECOST
            Else                               ' emergency mode or no more finalizers
                MemPutByte g + GS_GCSTATE, GCSpause
                work = 0
            End If
        Case Else
            work = 0
    End Select
    MemPutByte g + GS_GCSTOPEM, 0
    singlestep = work
End Function

' lgc.c:1662  void luaC_runtilstate (lua_State *L, int statesmask)
Public Sub luaC_runtilstate(ByVal L As Long, ByVal statesmask As Long)
    Dim g As Long
    g = G_(L)
    Do While (statesmask And Pow2(MemGetByte(g + GS_GCSTATE))) = 0
        singlestep L
    Loop
End Sub

' lgc.c:1677  static void incstep (lua_State *L, global_State *g)
Private Sub incstep(ByVal L As Long, ByVal g As Long)
    Dim stepmul As Long
    Dim debt As Long
    Dim stepsize As Long
    Dim work As Long

    stepmul = getgcparam(MemGetByte(g + GS_GCSTEPMUL)) Or 1  ' avoid division by 0
    debt = (MemGetLong(g + GS_GCDEBT) \ WORK2MEM) * stepmul
    If MemGetByte(g + GS_GCSTEPSIZE) <= 30 Then
        stepsize = (Pow2(MemGetByte(g + GS_GCSTEPSIZE)) \ WORK2MEM) * stepmul
    Else
        stepsize = MAX_LMEM                         ' overflow; keep maximum
    End If
    Do                                            ' repeat until pause/credit
        work = singlestep(L)                      ' perform one single step
        debt = debt - work
    Loop While debt > -stepsize And MemGetByte(g + GS_GCSTATE) <> GCSpause
    If MemGetByte(g + GS_GCSTATE) = GCSpause Then
        setpause g                                ' pause until next cycle
    Else
        debt = (debt \ stepmul) * WORK2MEM        ' work units to bytes
        luaE_setdebt g, debt
    End If
End Sub

' lgc.c:1700  void luaC_step (lua_State *L)
Public Sub luaC_step(ByVal L As Long)
    Dim g As Long
    g = G_(L)
    If Not gcrunning(g) Then                      ' not running?
        luaE_setdebt g, -2000
    Else
        If isdecGCmodegen(g) Then
            genstep L, g
        Else
            incstep L, g
        End If
    End If
End Sub

' lgc.h:167  luaC_checkGC(L)
Public Sub luaC_checkGC(ByVal L As Long)
    If MemGetLong(G_(L) + GS_GCDEBT) > 0 Then luaC_step L
End Sub

' lvm.c:1135  #define checkGC(L,c) \
'               { luaC_condGC(L, (savepc(L), L->top.p = (c)), updatetrap(ci)); ... }
' The VM stores new objects in registers that may be above the current top
' (the top only covers the arguments of the active frame). A GC step scans the
' stack up to 'top', so 'top' must be published first or the new object can be
' collected while still only referenced from the register.
Public Sub luaC_checkGCTop(ByVal L As Long, ByVal top As Long)
    If MemGetLong(G_(L) + GS_GCDEBT) > 0 Then
        MemPutLong L + LS_TOP, top
        luaC_step L
    End If
End Sub

' lgc.c:1720  static void fullinc (lua_State *L, global_State *g)
Private Sub fullinc(ByVal L As Long, ByVal g As Long)
    If keepinvariant(g) Then                      ' black objects?
        entersweep L                              ' sweep everything back to white
    End If
    luaC_runtilstate L, Pow2(GCSpause)
    luaC_runtilstate L, Pow2(GCSpropagate)        ' start new cycle
    MemPutByte g + GS_GCSTATE, GCSenteratomic     ' go straight to atomic phase
    luaC_runtilstate L, Pow2(GCScallfin)          ' run up to finalizers
    luaC_runtilstate L, Pow2(GCSpause)            ' finish collection
    setpause g
End Sub

' lgc.c:1740  void luaC_fullgc (lua_State *L, int isemergency)
Public Sub luaC_fullgc(ByVal L As Long, ByVal isemergency As Long)
    Dim g As Long
    g = G_(L)
    MemPutByte g + GS_GCEMERGENCY, isemergency    ' set flag
    If MemGetByte(g + GS_GCKIND) = KGC_INC Then
        fullinc L, g
    Else
        fullgen L, g
    End If
    MemPutByte g + GS_GCEMERGENCY, 0
End Sub
