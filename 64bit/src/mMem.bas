Attribute VB_Name = "mMem"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\lmem.c (215 lines)
' Header : lmem.h
' Role   : Memory manager facade over the allocator
' Status : TRANSLATED (lmem.c 1:1; macro wrappers included)
'
' Do not rename this module: the translation ledger and the porting guide
' reference it by this name. Keep the C function names (VB6 is case-insensitive).
'
' Function checklist (source line, C name):
'   [x]    69  firsttry            (EMERGENCYGCTESTS is off in the reference
'                                   build, so this is callfrealloc)
'   [x]    97  luaM_growaux_
'   [x]   128  luaM_shrinkvector_
'   [x]   142  luaM_toobig
'   [x]   150  luaM_free_
'   [x]   162  tryagain
'   [x]   176  luaM_realloc_
'   [x]   192  luaM_saferealloc_
'   [x]   201  luaM_malloc_
'
' Macro translations from lmem.h are at the end of the module.
'
' Cross-module dependencies (all incremental, documented at their definition):
'   mDo.luaD_throw        - raises through the lua_longjmp chain
'   mGC.luaC_fullgc       - emergency collection (no-op until mGC is done)
'   mDebug.luaG_runerror_* - error message construction (raise only for now)
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'===============================================================================
Option Explicit

' Minimum size for arrays during parsing (lmem.c:94).
Private Const MINSIZEARRAY As Long = 4

'--- allocator plumbing ---------------------------------------------------------

' #define callfrealloc(g,block,os,ns) ((*g->frealloc)(g->ud, block, os, ns))
Public Function callfrealloc(ByVal g As Long, ByVal block As Long, ByVal osize As Long, ByVal nsize As Long) As Long
    callfrealloc = CallAlloc(MemGetLong(g + GS_FREALLOC), MemGetLong(g + GS_UD), block, osize, nsize)
End Function

' #define completestate(g) ttisnil(&g->nilvalue)
Public Function completestate(ByVal g As Long) As Boolean
    completestate = (MemGetByte(g + GS_NILVALUE + TV_TT) = LUA_VNIL)
End Function

' #define cantryagain(g) (completestate(g) && !g->gcstopem)
Public Function cantryagain(ByVal g As Long) As Boolean
    cantryagain = completestate(g) And (MemGetByte(g + GS_GCSTOPEM) = 0)
End Function

' lmem.c:69  static void *firsttry (global_State *g, void *block,
'                                  size_t os, size_t ns)
' With EMERGENCYGCTESTS undefined (the reference build) lmem.c:76 defines
' firsttry as callfrealloc. Kept as a procedure so the call sites read exactly
' like the C source.
Public Function firsttry(ByVal g As Long, ByVal block As Long, ByVal osize As Long, ByVal nsize As Long) As Long
    firsttry = callfrealloc(g, block, osize, nsize)
End Function

'--- array helpers (lmem.c:83-139) ----------------------------------------------

' lmem.c:97  void *luaM_growaux_ (lua_State *L, void *block, int nelems,
'                                int *psize, int size_elems, int limit,
'                                const char *what)
Public Function luaM_growaux_(ByVal L As Long, ByVal block As Long, ByVal nelems As Long, _
                              ByVal psize As Long, ByVal size_elems As Long, _
                              ByVal limit As Long, ByVal what As Long) As Long
    Dim newblock As Long
    Dim size As Long

    size = MemGetLong(psize)
    If nelems + 1 <= size Then          ' does one extra element still fit?
        luaM_growaux_ = block           ' nothing to be done
        Exit Function
    End If

    If size >= limit \ 2 Then           ' cannot double it?
        If size >= limit Then           ' cannot grow even a little?
            luaG_runerror_toomany L, what, limit
            ' luaG_runerror_toomany never returns (luaD_throw raises).
        End If
        size = limit                    ' still have at least one free place
    Else
        size = size * 2
        If size < MINSIZEARRAY Then size = MINSIZEARRAY
    End If

    ' 'limit' ensures that the multiplication below will not overflow.
    newblock = luaM_saferealloc_(L, block, MemGetLong(psize) * size_elems, size * size_elems)
    MemPutLong psize, size              ' update only when everything else is OK
    luaM_growaux_ = newblock
End Function

' lmem.c:128  void *luaM_shrinkvector_ (lua_State *L, void *block, int *size,
'                                       int final_n, int size_elem)
Public Function luaM_shrinkvector_(ByVal L As Long, ByVal block As Long, ByVal psize As Long, _
                                   ByVal final_n As Long, ByVal size_elem As Long) As Long
    Dim newblock As Long
    Dim oldsize As Long
    Dim newsize As Long

    oldsize = MemGetLong(psize) * size_elem
    newsize = final_n * size_elem
    ' lua_assert(newsize <= oldsize)
    newblock = luaM_saferealloc_(L, block, oldsize, newsize)
    MemPutLong psize, final_n
    luaM_shrinkvector_ = newblock
End Function

'--- error reporting ------------------------------------------------------------

' lmem.c:142  l_noret luaM_toobig (lua_State *L)
Public Sub luaM_toobig(ByVal L As Long)
    luaG_runerror_toobig L
End Sub

'--- free / realloc (lmem.c:147-198) ---------------------------------------------

' lmem.c:150  void luaM_free_ (lua_State *L, void *block, size_t osize)
Public Sub luaM_free_(ByVal L As Long, ByVal block As Long, ByVal osize As Long)
    Dim g As Long
    g = G_(L)
    ' lua_assert((osize == 0) == (block == NULL))
    callfrealloc g, block, osize, 0
    MemPutLong g + GS_GCDEBT, MemGetLong(g + GS_GCDEBT) - osize
End Sub

' lmem.c:162  static void *tryagain (lua_State *L, void *block,
'                                    size_t osize, size_t nsize)
Public Function tryagain(ByVal L As Long, ByVal block As Long, ByVal osize As Long, ByVal nsize As Long) As Long
    Dim g As Long
    g = G_(L)
    If cantryagain(g) Then
        luaC_fullgc L, 1                ' try to free some memory...
        tryagain = callfrealloc(g, block, osize, nsize)  ' try again
    Else
        tryagain = 0                    ' cannot run an emergency collection
    End If
End Function

' lmem.c:176  void *luaM_realloc_ (lua_State *L, void *block, size_t osize,
'                                                      size_t nsize)
Public Function luaM_realloc_(ByVal L As Long, ByVal block As Long, ByVal osize As Long, ByVal nsize As Long) As Long
    Dim newblock As Long
    Dim g As Long

    g = G_(L)
    ' lua_assert((osize == 0) == (block == NULL))
    newblock = firsttry(g, block, osize, nsize)
    If newblock = 0 And nsize > 0 Then
        newblock = tryagain(L, block, osize, nsize)
        If newblock = 0 Then           ' still no memory?
            luaM_realloc_ = 0          ' do not update 'GCdebt'
            Exit Function
        End If
    End If
    ' lua_assert((nsize == 0) == (newblock == NULL))
    MemPutLong g + GS_GCDEBT, (MemGetLong(g + GS_GCDEBT) + nsize) - osize
    luaM_realloc_ = newblock
End Function

' lmem.c:192  void *luaM_saferealloc_ (lua_State *L, void *block, size_t osize,
'                                                          size_t nsize)
Public Function luaM_saferealloc_(ByVal L As Long, ByVal block As Long, ByVal osize As Long, ByVal nsize As Long) As Long
    Dim newblock As Long
    newblock = luaM_realloc_(L, block, osize, nsize)
    If newblock = 0 And nsize > 0 Then  ' allocation failed?
        luaM_error L
    End If
    luaM_saferealloc_ = newblock
End Function

' lmem.c:201  void *luaM_malloc_ (lua_State *L, size_t size, int tag)
Public Function luaM_malloc_(ByVal L As Long, ByVal size As Long, ByVal tag As Long) As Long
    Dim g As Long
    Dim newblock As Long

    If size = 0 Then
        luaM_malloc_ = 0                ' that's all
        Exit Function
    End If

    g = G_(L)
    newblock = firsttry(g, 0, tag, size)
    If newblock = 0 Then
        newblock = tryagain(L, 0, tag, size)
        If newblock = 0 Then luaM_error L
    End If
    MemPutLong g + GS_GCDEBT, MemGetLong(g + GS_GCDEBT) + size
    luaM_malloc_ = newblock
End Function

'--- lmem.h macros --------------------------------------------------------------

' #define luaM_error(L) luaD_throw(L, LUA_ERRMEM)
Public Sub luaM_error(ByVal L As Long)
    luaD_throw L, LUA_ERRMEM
End Sub

' #define luaM_testsize(n,e) (sizeof(n) >= sizeof(size_t) && \
'                             (size_t)(n) + 1 > MAX_SIZET/(e))
' sizeof(int) == sizeof(size_t) == 4 in this profile, so the first operand is
' always true. (size_t)(n) + 1 > MAX_SIZET/e  <=>  n >= MAX_SIZET/e.
Public Function luaM_testsize(ByVal n As Long, ByVal elemSize As Long) As Boolean
    Dim maxN As Long
    If elemSize <= 0 Then elemSize = 1
    If elemSize = 1 Then
        maxN = -1                        ' MAX_SIZET (2^32-1 as a bit pattern)
    Else
        maxN = U32Div(-1, elemSize)
    End If
    luaM_testsize = Not U32Less(n, maxN)
End Function

' #define luaM_checksize(L,n,e) (luaM_testsize(n,e) ? luaM_toobig(L) : ...)
Public Sub luaM_checksize(ByVal L As Long, ByVal n As Long, ByVal elemSize As Long)
    If luaM_testsize(n, elemSize) Then luaM_toobig L
End Sub

' #define luaM_limitN(n,t) ((size_t)(n) <= MAX_SIZET/sizeof(t) ? (n) : ...)
Public Function luaM_limitN(ByVal n As Long, ByVal elemSize As Long) As Long
    Dim maxN As Long
    If elemSize <= 0 Then elemSize = 1
    If elemSize = 1 Then
        maxN = -1
    Else
        maxN = U32Div(-1, elemSize)
    End If
    If U32LessEq(n, maxN) Then
        luaM_limitN = n
    Else
        luaM_limitN = maxN
    End If
End Function

' #define luaM_reallocvchar(L,b,on,n) \
'   (char *)luaM_saferealloc_(L, (b), (on)*sizeof(char), (n)*sizeof(char))
Public Function luaM_reallocvchar(ByVal L As Long, ByVal block As Long, ByVal oldn As Long, ByVal n As Long) As Long
    luaM_reallocvchar = luaM_saferealloc_(L, block, oldn, n)
End Function

' #define luaM_freemem(L,b,s) luaM_free_(L,(b),(s))
Public Sub luaM_freemem(ByVal L As Long, ByVal block As Long, ByVal size As Long)
    luaM_free_ L, block, size
End Sub

' #define luaM_free(L,b) luaM_free_(L,(b),sizeof(*(b)))
' The translated call sites always pass the size explicitly (VB6 has no
' sizeof), so this name takes it as a parameter.
Public Sub luaM_free(ByVal L As Long, ByVal block As Long, ByVal size As Long)
    luaM_free_ L, block, size
End Sub

' #define luaM_freearray(L,b,n) luaM_free_(L,(b),(n)*sizeof(*(b)))
Public Sub luaM_freearray(ByVal L As Long, ByVal block As Long, ByVal n As Long, ByVal elemSize As Long)
    luaM_free_ L, block, n * elemSize
End Sub

' #define luaM_new(L,t) (t *)luaM_malloc_(L,sizeof(t),0)
Public Function luaM_new(ByVal L As Long, ByVal size As Long) As Long
    luaM_new = luaM_malloc_(L, size, 0)
End Function

' #define luaM_newvector(L,n,t) (t *)luaM_malloc_(L,(n)*sizeof(t),0)
Public Function luaM_newvector(ByVal L As Long, ByVal n As Long, ByVal elemSize As Long) As Long
    luaM_newvector = luaM_malloc_(L, n * elemSize, 0)
End Function

' #define luaM_newvectorchecked(L,n,t) \
'   (luaM_checksize(L,n,sizeof(t)), luaM_newvector(L,n,t))
Public Function luaM_newvectorchecked(ByVal L As Long, ByVal n As Long, ByVal elemSize As Long) As Long
    luaM_checksize L, n, elemSize
    luaM_newvectorchecked = luaM_newvector(L, n, elemSize)
End Function

' #define luaM_newobject(L,tag,s) luaM_malloc_(L,(s),tag)
Public Function luaM_newobject(ByVal L As Long, ByVal tag As Long, ByVal size As Long) As Long
    luaM_newobject = luaM_malloc_(L, size, tag)
End Function

' #define luaM_growvector(L,v,nelems,size,t,limit,e) \
'   ((v)=cast(t *, luaM_growaux_(L,v,nelems,&(size),sizeof(t), \
'                                luaM_limitN(limit,t),e)))
' The C macro assigns through 'v'. The translated call site performs the
' assignment itself:
'
'     v = luaM_growvector(L, v, nelems, VarPtr(size), elemSize, limit, what)
'
Public Function luaM_growvector(ByVal L As Long, ByVal block As Long, ByVal nelems As Long, _
                                ByVal psize As Long, ByVal elemSize As Long, _
                                ByVal limit As Long, ByVal what As Long) As Long
    luaM_growvector = luaM_growaux_(L, block, nelems, psize, elemSize, _
                                    luaM_limitN(limit, elemSize), what)
End Function

' #define luaM_reallocvector(L,v,oldn,n,t) \
'   ((t *)luaM_realloc_(L, v, (oldn)*sizeof(t), (n)*sizeof(t)))
Public Function luaM_reallocvector(ByVal L As Long, ByVal block As Long, ByVal oldn As Long, _
                                   ByVal n As Long, ByVal elemSize As Long) As Long
    luaM_reallocvector = luaM_realloc_(L, block, oldn * elemSize, n * elemSize)
End Function

' #define luaM_shrinkvector(L,v,size,fs,t) \
'   ((v)=cast(t *, luaM_shrinkvector_(L, v, &(size), fs, sizeof(t))))
Public Function luaM_shrinkvector(ByVal L As Long, ByVal block As Long, ByVal psize As Long, _
                                  ByVal fs As Long, ByVal elemSize As Long) As Long
    luaM_shrinkvector = luaM_shrinkvector_(L, block, psize, fs, elemSize)
End Function
