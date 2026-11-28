Attribute VB_Name = "mTable"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\ltable.c (1001 lines)
' Header : ltable.h
' Role   : Lua tables: array part + chained scatter hash part
' Status : TRANSLATED (ltable.c 1:1)
'
' Function checklist (source line, C name):
'   [x]   108  hashint
'   [x]   131  l_hashfloat
'   [x]   151  mainpositionTV
'   [x]   193  mainpositionfromnode
'   [x]   220  equalkey
'   [x]   256  luaH_realasize
'   [x]   284  ispow2realasize
'   [x]   289  setlimittosize
'   [x]   305  getgeneric
'   [x]   324  arrayindex
'   [x]   337  findindex
'   [x]   355  luaH_next
'   [x]   377  freehash
'   [x]   397  computesizes
'   [x]   419  countint
'   [x]   435  numusearray
'   [x]   462  numusehash
'   [x]   486  setnodevector
'   [x]   514  reinsert
'   [x]   533  exchangehashpart
'   [x]   559  luaH_resize
'   [x]   596  luaH_resizearray
'   [x]   604  rehash
'   [x]   632  luaH_new
'   [x]   644  luaH_free
'   [x]   651  getfreepos
'   [x]   671  luaH_newkey
'   [x]   751  luaH_getint
'   [x]   779  luaH_getshortstr
'   [x]   795  luaH_getstr
'   [x]   809  luaH_get
'   [x]   832  luaH_finishset
'   [x]   845  luaH_set
'   [x]   851  luaH_setint
'   [x]   876  hash_search
'   [x]   901  binsearch
'   [x]   944  luaH_getn
'
' 'dummynode_' and 'absentkey' are static C data. VB6 cannot initialise an
' array/struct statically, so they are allocated once by TableInit (called
' lazily by dummynode()/absentkey()).
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'===============================================================================
Option Explicit

' ltable.c:46  MAXABITS = sizeof(int)*CHAR_BIT - 1
Private Const MAXABITS As Long = 31
' ltable.c:54  MAXASIZE = luaM_limitN(1u << MAXABITS, TValue)
Private Const MAXASIZE As Long = 268435455
' ltable.c:60  MAXHBITS = MAXABITS - 1
Private Const MAXHBITS As Long = 30
' ltable.c:68  MAXHSIZE = luaM_limitN(1u << MAXHBITS, Node)
Private Const MAXHSIZE As Long = 178956970
' lobject.h:743  BITRAS = 1 << 7 (stored in Table.flags)
Private Const BITRAS As Long = 128
' ltm.h:54  maskflags = ~(~0u << (TM_EQ + 1)) = 0x3F
Private Const MASKFLAGS As Long = 63
' <limits.h>
Private Const INT_MAX As Long = 2147483647

'--- static data ---------------------------------------------------------------

Private m_dummynode As Long
Private m_absentkey As Long

' Allocates dummynode_ and absentkey. Idempotent.
Public Sub TableInit()
    If m_dummynode <> 0 Then Exit Sub
    m_dummynode = MemAllocZero(ND_SIZE)
    MemPutByte m_dummynode + ND_TT, LUA_VEMPTY   ' value is empty
    MemPutByte m_dummynode + ND_KEYTT, LUA_VNIL  ' key is nil
    MemPutLong m_dummynode + ND_NEXT, 0
    m_absentkey = MemAllocZero(TV_SIZE)
    MemPutByte m_absentkey + TV_TT, LUA_VABSTKEY
End Sub

' #define dummynode (&dummynode_)
Private Function dummynode() As Long
    If m_dummynode = 0 Then TableInit
    dummynode = m_dummynode
End Function

' static const TValue absentkey = {ABSTKEYCONSTANT};
Private Function absentkey() As Long
    If m_absentkey = 0 Then TableInit
    absentkey = m_absentkey
End Function

'--- small macros --------------------------------------------------------------

' #define gnode(t,i) (&(t)->node[i])
Private Function gnode_(ByVal t As Long, ByVal i As Long) As Long
    gnode_ = MemGetLong(t + TB_NODE) + i * ND_SIZE
End Function

'--- array-size flags ----------------------------------------------------------

' #define isrealasize(t) (!((t)->flags & BITRAS))
Private Function isrealasize(ByVal t As Long) As Boolean
    isrealasize = ((MemGetByte(t + TB_FLAGS) And BITRAS) = 0)
End Function

' #define setrealasize(t) ((t)->flags &= cast_byte(~BITRAS))
Private Sub setrealasize(ByVal t As Long)
    MemPutByte t + TB_FLAGS, MemGetByte(t + TB_FLAGS) And Not BITRAS
End Sub

' #define setnorealasize(t) ((t)->flags |= BITRAS)
Private Sub setnorealasize(ByVal t As Long)
    MemPutByte t + TB_FLAGS, MemGetByte(t + TB_FLAGS) Or BITRAS
End Sub

' #define ispow2(x) (((x) & ((x) - 1)) == 0)
Private Function ispow2(ByVal x As Long) As Boolean
    ispow2 = ((x And SubW32(x, 1)) = 0)
End Function

' #define invalidateTMcache(t) ((t)->flags &= ~maskflags)
Public Sub invalidateTMcache(ByVal t As Long)
    MemPutByte t + TB_FLAGS, MemGetByte(t + TB_FLAGS) And Not MASKFLAGS
End Sub

'--- hash functions ------------------------------------------------------------

' #define hashpow2(t,n) (gnode(t, lmod((n), sizenode(t))))
Private Function hashpow2(ByVal t As Long, ByVal n As Long) As Long
    hashpow2 = gnode_(t, lmod(n, sizenode(t)))
End Function

' #define hashmod(t,n) (gnode(t, ((n) % ((sizenode(t)-1)|1))))
Private Function hashmod(ByVal t As Long, ByVal n As Long) As Long
    hashmod = gnode_(t, U32Mod(n, (sizenode(t) - 1) Or 1))
End Function

' #define hashstr(t,str) hashpow2(t, (str)->hash)
Private Function hashstr(ByVal t As Long, ByVal ts As Long) As Long
    hashstr = hashpow2(t, MemGetLong(ts + TS_HASH))
End Function

' #define hashboolean(t,p) hashpow2(t, p)
Private Function hashboolean(ByVal t As Long, ByVal p As Long) As Long
    hashboolean = hashpow2(t, p)
End Function

' #define hashpointer(t,p) hashmod(t, point2uint(p))
Private Function hashpointer(ByVal t As Long, ByVal p As Long) As Long
    hashpointer = hashmod(t, p)
End Function

' ltable.c:108  static Node *hashint (const Table *t, lua_Integer i)
Private Function hashint(ByVal t As Long, ByVal i As Currency) As Long
    Dim d As Long
    Dim q As Currency
    Dim r As Currency
    d = (sizenode(t) - 1) Or 1
    If I64UCmp(i, I64FromLong(INT_MAX)) <= 0 Then
        hashint = gnode_(t, I64Lo(i) Mod d)
    Else
        I64UDivMod i, I64FromLong(d), q, r
        hashint = gnode_(t, I64Lo(r))
    End If
End Function

' ltable.c:131  static int l_hashfloat (lua_Number n)
Private Function l_hashfloat(ByVal n As Double) As Long
    Dim e As Long
    Dim ni As Long
    Dim u As Long

    n = l_frexp(n, e) * 2147483648#                 ' * -cast_num(INT_MIN)
    If Not lua_numbertointeger(n, ni) Then          ' inf/-inf/NaN?
        l_hashfloat = 0
    Else
        u = AddW32(e, ni)                           ' cast_uint(i)+cast_uint(ni)
        If U32Cmp(u, INT_MAX) <= 0 Then
            l_hashfloat = u
        Else
            l_hashfloat = Not u
        End If
    End If
End Function

' ltable.c:151  static Node *mainpositionTV (const Table *t, const TValue *key)
Private Function mainpositionTV(ByVal t As Long, ByVal key As Long) As Long
    Select Case ttypetag(key)
        Case LUA_VNUMINT
            mainpositionTV = hashint(t, ivalue64(key))
        Case LUA_VNUMFLT
            mainpositionTV = hashmod(t, l_hashfloat(fltvalue(key)))
        Case LUA_VSHRSTR
            mainpositionTV = hashstr(t, tsvalue(key))
        Case LUA_VLNGSTR
            mainpositionTV = hashpow2(t, luaS_hashlongstr(tsvalue(key)))
        Case LUA_VFALSE
            mainpositionTV = hashboolean(t, 0)
        Case LUA_VTRUE
            mainpositionTV = hashboolean(t, 1)
        Case LUA_VLIGHTUSERDATA
            mainpositionTV = hashpointer(t, pvalue(key))
        Case LUA_VLCF, LUA_VLVBF
            mainpositionTV = hashpointer(t, fvalue(key))
        Case Else
            mainpositionTV = hashpointer(t, gcvalue(key))
    End Select
End Function

' ltable.c:193  Node *mainpositionfromnode (const Table *t, Node *nd)
Public Function mainpositionfromnode(ByVal t As Long, ByVal nd As Long) As Long
    Dim key(0 To TV_SIZE - 1) As Byte
    getnodekey 0, VarPtr(key(0)), nd
    mainpositionfromnode = mainpositionTV(t, VarPtr(key(0)))
End Function

' ltable.c:220  static int equalkey (const TValue *k1, const Node *n2, int deadok)
Private Function equalkey(ByVal k1 As Long, ByVal n2 As Long, ByVal deadok As Boolean) As Boolean
    Dim kt As Long

    kt = keytt(n2)
    If (rawtt(k1) <> kt) And _
       Not (deadok And keyisdead(n2) And iscollectable(k1)) Then
        Exit Function                                   ' cannot be same key
    End If

    If kt = ctb(LUA_VLNGSTR) Then
        equalkey = luaS_eqlngstr(tsvalue(k1), keystrval(n2))
        Exit Function
    End If

    Select Case kt
        Case LUA_VNIL, LUA_VFALSE, LUA_VTRUE
            equalkey = True
        Case LUA_VNUMINT
            equalkey = I64Eq(ivalue64(k1), keyival64(n2))
        Case LUA_VNUMFLT
            equalkey = l_eq(fltvalue(k1), fltvalueraw(keyval(n2)))
        Case LUA_VLIGHTUSERDATA
            equalkey = (pvalue(k1) = pvalueraw(keyval(n2)))
        Case LUA_VLCF, LUA_VLVBF
            equalkey = (fvalue(k1) = fvalueraw(keyval(n2)))
        Case Else
            equalkey = (gcvalue(k1) = gcvalueraw(keyval(n2)))
    End Select
End Function

'--- array sizes ---------------------------------------------------------------

' #define limitequalsasize(t) (isrealasize(t) || ispow2((t)->alimit))
Private Function limitequalsasize(ByVal t As Long) As Boolean
    limitequalsasize = isrealasize(t) Or ispow2(MemGetLong(t + TB_ALIMIT))
End Function

' ltable.c:256  unsigned int luaH_realasize (const Table *t)
Public Function luaH_realasize(ByVal t As Long) As Long
    Dim sz As Long
    If limitequalsasize(t) Then
        luaH_realasize = MemGetLong(t + TB_ALIMIT)
    Else
        sz = MemGetLong(t + TB_ALIMIT)
        sz = sz Or U32Shr(sz, 1)
        sz = sz Or U32Shr(sz, 2)
        sz = sz Or U32Shr(sz, 4)
        sz = sz Or U32Shr(sz, 8)
        sz = sz Or U32Shr(sz, 16)
        sz = sz + 1
        luaH_realasize = sz
    End If
End Function

' ltable.c:284  static int ispow2realasize (const Table *t)
Private Function ispow2realasize(ByVal t As Long) As Boolean
    ispow2realasize = (Not isrealasize(t)) Or ispow2(MemGetLong(t + TB_ALIMIT))
End Function

' ltable.c:289  static unsigned int setlimittosize (Table *t)
Private Function setlimittosize(ByVal t As Long) As Long
    MemPutLong t + TB_ALIMIT, luaH_realasize(t)
    setrealasize t
    setlimittosize = MemGetLong(t + TB_ALIMIT)
End Function

'--- generic get ---------------------------------------------------------------

' ltable.c:305  static const TValue *getgeneric (Table *t, const TValue *key,
'                                               int deadok)
Private Function getgeneric(ByVal t As Long, ByVal key As Long, ByVal deadok As Boolean) As Long
    Dim n As Long
    Dim nx As Long

    n = mainpositionTV(t, key)
    Do
        If equalkey(key, n, deadok) Then
            getgeneric = gval(n)                        ' that's it
            Exit Function
        End If
        nx = gnext(n)
        If nx = 0 Then
            getgeneric = absentkey()                    ' not found
            Exit Function
        End If
        n = n + nx * ND_SIZE
    Loop
End Function

'--- traversal -----------------------------------------------------------------

' ltable.c:324  static unsigned int arrayindex (lua_Integer k)
Private Function arrayindex(ByVal k As Long) As Long
    If U32Cmp(SubW32(k, 1), MAXASIZE) < 0 Then           ' k in [1, MAXASIZE]?
        arrayindex = k
    Else
        arrayindex = 0
    End If
End Function

Private Function arrayindex64(ByVal k As Currency) As Long
    If I64Cmp(k, I64One()) < 0 Then
        arrayindex64 = 0
    ElseIf I64Cmp(k, I64FromLong(MAXASIZE)) > 0 Then
        arrayindex64 = 0
    Else
        arrayindex64 = I64Lo(k)
    End If
End Function

' ltable.c:337  static unsigned int findindex (lua_State *L, Table *t,
'                                              TValue *key, unsigned int asize)
Private Function findindex(ByVal L As Long, ByVal t As Long, ByVal key As Long, _
                           ByVal asize As Long) As Long
    Dim i As Long
    Dim n As Long

    If ttisnil(key) Then
        findindex = 0                                   ' first iteration
        Exit Function
    End If
    If ttisinteger(key) Then i = arrayindex64(ivalue64(key)) Else i = 0
    If U32Cmp(SubW32(i, 1), asize) < 0 Then              ' inside array part?
        findindex = i
        Exit Function
    End If

    n = getgeneric(t, key, True)
    If isabstkey(n) Then
        luaG_runerror L, "invalid key to 'next'"         ' key not found
        Exit Function
    End If
    i = (nodefromval(n) - gnode_(t, 0)) \ ND_SIZE         ' key index in hash
    findindex = (i + 1) + asize                          ' numbered after array
End Function

' ltable.c:355  int luaH_next (lua_State *L, Table *t, StkId key)
Public Function luaH_next(ByVal L As Long, ByVal t As Long, ByVal key As Long) As Long
    Dim asize As Long
    Dim i As Long
    Dim n As Long

    asize = luaH_realasize(t)
    i = findindex(L, t, s2v(key), asize)                 ' find original key
    Do While i < asize                                   ' first, array part
        If Not isempty(MemGetLong(t + TB_ARRAY) + i * TV_SIZE) Then
            setivalue s2v(key), i + 1
            setobj2s L, key + TV_SIZE, MemGetLong(t + TB_ARRAY) + i * TV_SIZE
            luaH_next = 1
            Exit Function
        End If
        i = i + 1
    Loop
    i = i - asize
    Do While i < sizenode(t)                             ' then, hash part
        n = gnode_(t, i)
        If Not isempty(gval(n)) Then
            getnodekey L, s2v(key), n
            setobj2s L, key + TV_SIZE, gval(n)
            luaH_next = 1
            Exit Function
        End If
        i = i + 1
    Loop
    luaH_next = 0                                        ' no more elements
End Function

' ltable.c:377  static void freehash (lua_State *L, Table *t)
Private Sub freehash(ByVal L As Long, ByVal t As Long)
    If Not isdummy(t) Then
        luaM_freearray L, MemGetLong(t + TB_NODE), sizenode(t), ND_SIZE
    End If
End Sub

'--- rehash --------------------------------------------------------------------

' ltable.c:397  static unsigned int computesizes (unsigned int nums[],
'                                               unsigned int *pna)
Private Function computesizes(ByRef nums() As Long, ByRef pna As Long) As Long
    Dim i As Long
    Dim twotoi As Long
    Dim a As Long
    Dim na As Long
    Dim optimal As Long

    a = 0
    na = 0
    optimal = 0
    i = 0
    twotoi = 1
    Do While twotoi <> 0 And U32Cmp(pna, U32Shr(twotoi, 1)) > 0
        a = a + nums(i)
        If U32Cmp(a, U32Shr(twotoi, 1)) > 0 Then         ' more than half?
            optimal = twotoi
            na = a
        End If
        i = i + 1
        twotoi = U32Shl(twotoi, 1)
    Loop
    pna = na
    computesizes = optimal
End Function

' ltable.c:419  static int countint (lua_Integer key, unsigned int *nums)
Private Function countint(ByVal key As Long, ByRef nums() As Long) As Long
    Dim k As Long
    k = arrayindex(key)
    If k <> 0 Then                                       ' appropriate index?
        nums(luaO_ceillog2(k)) = nums(luaO_ceillog2(k)) + 1
        countint = 1
    Else
        countint = 0
    End If
End Function

Private Function countint64(ByVal key As Currency, ByRef nums() As Long) As Long
    Dim k As Long
    k = arrayindex64(key)
    If k <> 0 Then
        nums(luaO_ceillog2(k)) = nums(luaO_ceillog2(k)) + 1
        countint64 = 1
    Else
        countint64 = 0
    End If
End Function

' ltable.c:435  static unsigned int numusearray (const Table *t,
'                                               unsigned int *nums)
Private Function numusearray(ByVal t As Long, ByRef nums() As Long) As Long
    Dim lg As Long
    Dim ttlg As Long
    Dim ause As Long
    Dim i As Long
    Dim asize As Long
    Dim lc As Long
    Dim lim As Long
    Dim base As Long

    ause = 0
    i = 1
    asize = MemGetLong(t + TB_ALIMIT)                    ' limitasasize(t)
    base = MemGetLong(t + TB_ARRAY)
    lg = 0
    ttlg = 1
    Do While lg <= MAXABITS
        lc = 0
        lim = ttlg
        If U32Cmp(lim, asize) > 0 Then
            lim = asize
            If i > lim Then Exit Do                      ' no more elements
        End If
        Do While i <= lim
            If Not isempty(base + (i - 1) * TV_SIZE) Then lc = lc + 1
            i = i + 1
        Loop
        nums(lg) = nums(lg) + lc
        ause = ause + lc
        lg = lg + 1
        ttlg = U32Shl(ttlg, 1)
    Loop
    numusearray = ause
End Function

' ltable.c:462  static int numusehash (const Table *t, unsigned int *nums,
'                                       unsigned int *pna)
Private Function numusehash(ByVal t As Long, ByRef nums() As Long, ByRef pna As Long) As Long
    Dim totaluse As Long
    Dim ause As Long
    Dim i As Long
    Dim n As Long

    totaluse = 0
    ause = 0
    i = sizenode(t)
    Do While i > 0
        i = i - 1
        n = gnode_(t, i)
        If Not isempty(gval(n)) Then
            If keyisinteger(n) Then ause = ause + countint64(keyival64(n), nums)
            totaluse = totaluse + 1
        End If
    Loop
    pna = pna + ause
    numusehash = totaluse
End Function

' ltable.c:486  static void setnodevector (lua_State *L, Table *t,
'                                          unsigned int size)
Private Sub setnodevector(ByVal L As Long, ByVal t As Long, ByVal size As Long)
    Dim i As Long
    Dim lsize As Long
    Dim n As Long

    If size = 0 Then                                     ' no hash part?
        MemPutLong t + TB_NODE, dummynode()              ' use dummynode
        MemPutByte t + TB_LSIZENODE, 0
        MemPutLong t + TB_LASTFREE, 0                    ' signals dummy
    Else
        lsize = luaO_ceillog2(size)
        If lsize > MAXHBITS Or U32Cmp(Pow2(lsize), MAXHSIZE) > 0 Then
            luaG_runerror L, "table overflow"
        End If
        size = twoto(lsize)
        MemPutLong t + TB_NODE, luaM_newvector(L, size, ND_SIZE)
        For i = 0 To size - 1
            n = MemGetLong(t + TB_NODE) + i * ND_SIZE
            MemPutLong n + ND_NEXT, 0
            setnilkey n
            setempty gval(n)
        Next i
        MemPutByte t + TB_LSIZENODE, lsize
        MemPutLong t + TB_LASTFREE, MemGetLong(t + TB_NODE) + size * ND_SIZE
    End If
End Sub

' ltable.c:514  static void reinsert (lua_State *L, Table *ot, Table *t)
Private Sub reinsert(ByVal L As Long, ByVal ot As Long, ByVal t As Long)
    Dim j As Long
    Dim size As Long
    Dim old As Long
    Dim k(0 To TV_SIZE - 1) As Byte

    size = sizenode(ot)
    For j = 0 To size - 1
        old = gnode_(ot, j)
        If Not isempty(gval(old)) Then
            getnodekey L, VarPtr(k(0)), old
            luaH_set L, t, VarPtr(k(0)), gval(old)
        End If
    Next j
End Sub

' ltable.c:533  static void exchangehashpart (Table *t1, Table *t2)
Private Sub exchangehashpart(ByVal t1 As Long, ByVal t2 As Long)
    Dim lsizenode As Long
    Dim node As Long
    Dim lastfree As Long

    lsizenode = MemGetByte(t1 + TB_LSIZENODE)
    node = MemGetLong(t1 + TB_NODE)
    lastfree = MemGetLong(t1 + TB_LASTFREE)
    MemPutByte t1 + TB_LSIZENODE, MemGetByte(t2 + TB_LSIZENODE)
    MemPutLong t1 + TB_NODE, MemGetLong(t2 + TB_NODE)
    MemPutLong t1 + TB_LASTFREE, MemGetLong(t2 + TB_LASTFREE)
    MemPutByte t2 + TB_LSIZENODE, lsizenode
    MemPutLong t2 + TB_NODE, node
    MemPutLong t2 + TB_LASTFREE, lastfree
End Sub

' ltable.c:559  void luaH_resize (lua_State *L, Table *t, unsigned int newasize,
'                                            unsigned int nhsize)
Public Sub luaH_resize(ByVal L As Long, ByVal t As Long, ByVal newasize As Long, ByVal nhsize As Long)
    Dim i As Long
    Dim newt(0 To TB_SIZE - 1) As Byte
    Dim pnewt As Long
    Dim oldasize As Long
    Dim newarray As Long

    pnewt = VarPtr(newt(0))
    oldasize = setlimittosize(t)
    setnodevector L, pnewt, nhsize                    ' new hash part
    If newasize < oldasize Then                       ' will array shrink?
        MemPutLong t + TB_ALIMIT, newasize            ' pretend new size
        exchangehashpart t, pnewt                     ' and new hash
        For i = newasize To oldasize - 1
            If Not isempty(MemGetLong(t + TB_ARRAY) + i * TV_SIZE) Then
                luaH_setint L, t, i + 1, MemGetLong(t + TB_ARRAY) + i * TV_SIZE
            End If
        Next i
        MemPutLong t + TB_ALIMIT, oldasize            ' restore size
        exchangehashpart t, pnewt                     ' and hash
    End If

    newarray = luaM_reallocvector(L, MemGetLong(t + TB_ARRAY), oldasize, newasize, TV_SIZE)
    If newarray = 0 And newasize > 0 Then             ' allocation failed?
        freehash L, pnewt
        luaM_error L
        Exit Sub
    End If
    exchangehashpart t, pnewt                         ' t gets new hash
    MemPutLong t + TB_ARRAY, newarray
    MemPutLong t + TB_ALIMIT, newasize
    For i = oldasize To newasize - 1                  ' clear new slice
        setempty newarray + i * TV_SIZE
    Next i
    reinsert L, pnewt, t                              ' newt has old hash
    freehash L, pnewt
End Sub

' ltable.c:596  void luaH_resizearray (lua_State *L, Table *t,
'                                          unsigned int nasize)
Public Sub luaH_resizearray(ByVal L As Long, ByVal t As Long, ByVal nasize As Long)
    Dim nsize As Long
    nsize = allocsizenode(t)
    luaH_resize L, t, nasize, nsize
End Sub

' ltable.c:604  static void rehash (lua_State *L, Table *t, const TValue *ek)
Private Sub rehash(ByVal L As Long, ByVal t As Long, ByVal ek As Long)
    Dim asize As Long
    Dim na As Long
    Dim nums(0 To MAXABITS) As Long
    Dim i As Long
    Dim totaluse As Long

    For i = 0 To MAXABITS
        nums(i) = 0
    Next i
    setlimittosize t
    na = numusearray(t, nums())
    totaluse = na
    totaluse = totaluse + numusehash(t, nums(), na)
    If ttisinteger(ek) Then na = na + countint64(ivalue64(ek), nums())
    totaluse = totaluse + 1
    asize = computesizes(nums(), na)
    luaH_resize L, t, asize, totaluse - na
End Sub

'--- table creation / destruction ----------------------------------------------

' ltable.c:632  Table *luaH_new (lua_State *L)
Public Function luaH_new(ByVal L As Long) As Long
    Dim t As Long
    t = luaC_newobj(L, LUA_VTABLE, TB_SIZE)
    MemPutLong t + TB_METATABLE, 0
    MemPutByte t + TB_FLAGS, MASKFLAGS                 ' no TM fields
    MemPutLong t + TB_ARRAY, 0
    MemPutLong t + TB_ALIMIT, 0
    setnodevector L, t, 0
    luaH_new = t
End Function

' ltable.c:644  void luaH_free (lua_State *L, Table *t)
Public Sub luaH_free(ByVal L As Long, ByVal t As Long)
    freehash L, t
    luaM_freearray L, MemGetLong(t + TB_ARRAY), luaH_realasize(t), TV_SIZE
    luaM_free L, t, TB_SIZE
End Sub

' ltable.c:651  static Node *getfreepos (Table *t)
Private Function getfreepos(ByVal t As Long) As Long
    Dim lf As Long
    If Not isdummy(t) Then
        lf = MemGetLong(t + TB_LASTFREE)
        Do While lf > MemGetLong(t + TB_NODE)
            lf = lf - ND_SIZE
            MemPutLong t + TB_LASTFREE, lf
            If keyisnil(lf) Then
                getfreepos = lf
                Exit Function
            End If
        Loop
    End If
    ' could not find a free place (returns NULL)
End Function

' ltable.c:671  static void luaH_newkey (lua_State *L, Table *t,
'                                       const TValue *key, TValue *value)
Private Sub luaH_newkey(ByVal L As Long, ByVal t As Long, ByVal key As Long, ByVal value As Long)
    Dim mp As Long
    Dim aux(0 To TV_SIZE - 1) As Byte
    Dim f As Long
    Dim othern As Long
    Dim k As Currency
    Dim nx As Long

    If ttisnil(key) Then
        luaG_runerror L, "table index is nil"
        Exit Sub
    ElseIf ttisfloat(key) Then
        Dim fv As Double
        fv = fltvalue(key)
        If luaV_flttointeger64(fv, k, F2Ieq) Then         ' fits an integer?
            setivalue64 VarPtr(aux(0)), k
            key = VarPtr(aux(0))                          ' insert as integer
        ElseIf IsNaNValue(fv) Then
            luaG_runerror L, "table index is NaN"
            Exit Sub
        End If
    End If
    If ttisnil(value) Then Exit Sub                       ' do not insert nils

    mp = mainpositionTV(t, key)
    If Not isempty(gval(mp)) Or isdummy(t) Then           ' main pos taken?
        f = getfreepos(t)                                 ' get a free place
        If f = 0 Then                                     ' cannot find one?
            rehash L, t, key                              ' grow table
            luaH_set L, t, key, value                     ' insert into grown
            Exit Sub
        End If
        othern = mainpositionfromnode(t, mp)
        If othern <> mp Then                              ' colliding out of pos?
            ' move colliding node into free position
            Do While othern + gnext(othern) * ND_SIZE <> mp
                othern = othern + gnext(othern) * ND_SIZE ' find previous
            Loop
            MemPutLong othern + ND_NEXT, (f - othern) \ ND_SIZE  ' rechain
            MemCopy f, mp, ND_SIZE                        ' *f = *mp
            If gnext(mp) <> 0 Then
                MemPutLong f + ND_NEXT, gnext(f) + (mp - f) \ ND_SIZE
                MemPutLong mp + ND_NEXT, 0                ' mp is free now
            End If
            setempty gval(mp)
        Else                                              ' colliding in own pos
            ' new node will go into free position
            If gnext(mp) <> 0 Then
                nx = gnext(mp)
                MemPutLong f + ND_NEXT, ((mp + nx * ND_SIZE) - f) \ ND_SIZE
            End If
            MemPutLong mp + ND_NEXT, (f - mp) \ ND_SIZE
            mp = f
        End If
    End If
    setnodekey L, mp, key
    luaC_barrierback L, t, key
    setobj2t L, gval(mp), value
End Sub

'--- lookups -------------------------------------------------------------------

' ltable.c:751  const TValue *luaH_getint (Table *t, lua_Integer key)
Public Function luaH_getint(ByVal t As Long, ByVal key As Long) As Long
    luaH_getint = luaH_getint64(t, I64FromLong(key))
End Function

' ltable.c:751  const TValue *luaH_getint (Table *t, lua_Integer key)
Public Function luaH_getint64(ByVal t As Long, ByVal key As Currency) As Long
    Dim alimit As Long
    Dim n As Long
    Dim nx As Long
    Dim k1 As Currency
    Dim limU As Currency

    alimit = MemGetLong(t + TB_ALIMIT)
    limU = I64FromLong(alimit)
    k1 = I64Sub(key, I64One())
    If I64UCmp(k1, limU) < 0 Then                        ' key in [1, alimit]?
        luaH_getint64 = MemGetLong(t + TB_ARRAY) + I64Lo(k1) * TV_SIZE
        Exit Function
    ElseIf Not isrealasize(t) And _
           I64UCmp(I64And(k1, I64Not(I64Sub(limU, I64One()))), limU) < 0 Then
        MemPutLong t + TB_ALIMIT, I64Lo(key)              ' '#t' is probably here
        luaH_getint64 = MemGetLong(t + TB_ARRAY) + I64Lo(k1) * TV_SIZE
        Exit Function
    End If
    n = hashint(t, key)
    Do
        If keyisinteger(n) And I64Eq(keyival64(n), key) Then
            luaH_getint64 = gval(n)
            Exit Function
        End If
        nx = gnext(n)
        If nx = 0 Then Exit Do
        n = n + nx * ND_SIZE
    Loop
    luaH_getint64 = absentkey()
End Function

' ltable.c:779  const TValue *luaH_getshortstr (Table *t, TString *key)
Public Function luaH_getshortstr(ByVal t As Long, ByVal key As Long) As Long
    Dim n As Long
    Dim nx As Long

    n = hashstr(t, key)
    Do
        If keyisshrstr(n) And keystrval(n) = key Then
            luaH_getshortstr = gval(n)
            Exit Function
        End If
        nx = gnext(n)
        If nx = 0 Then Exit Do
        n = n + nx * ND_SIZE
    Loop
    luaH_getshortstr = absentkey()
End Function

' ltable.c:795  const TValue *luaH_getstr (Table *t, TString *key)
Public Function luaH_getstr(ByVal t As Long, ByVal key As Long) As Long
    Dim ko(0 To TV_SIZE - 1) As Byte
    If MemGetByte(key + TS_TT) = LUA_VSHRSTR Then
        luaH_getstr = luaH_getshortstr(t, key)
    Else                                              ' long strings: generic
        setsvalue 0, VarPtr(ko(0)), key
        luaH_getstr = getgeneric(t, VarPtr(ko(0)), False)
    End If
End Function

' ltable.c:809  const TValue *luaH_get (Table *t, const TValue *key)
Public Function luaH_get(ByVal t As Long, ByVal key As Long) As Long
    Dim k As Currency
    Select Case ttypetag(key)
        Case LUA_VSHRSTR
            luaH_get = luaH_getshortstr(t, tsvalue(key))
        Case LUA_VNUMINT
            luaH_get = luaH_getint64(t, ivalue64(key))
        Case LUA_VNIL
            luaH_get = absentkey()
        Case LUA_VNUMFLT
            If luaV_flttointeger64(fltvalue(key), k, F2Ieq) Then  ' integral?
                luaH_get = luaH_getint64(t, k)                    ' specialized
            Else
                luaH_get = getgeneric(t, key, False)
            End If
        Case Else
            luaH_get = getgeneric(t, key, False)
    End Select
End Function

'--- sets ----------------------------------------------------------------------

' ltable.c:832  void luaH_finishset (lua_State *L, Table *t, const TValue *key,
'                                      const TValue *slot, TValue *value)
Public Sub luaH_finishset(ByVal L As Long, ByVal t As Long, ByVal key As Long, _
                         ByVal slot As Long, ByVal value As Long)
    If isabstkey(slot) Then
        luaH_newkey L, t, key, value
    Else
        setobj2t L, slot, value
    End If
End Sub

' ltable.c:845  void luaH_set (lua_State *L, Table *t, const TValue *key,
'                              TValue *value)
Public Sub luaH_set(ByVal L As Long, ByVal t As Long, ByVal key As Long, ByVal value As Long)
    Dim slot As Long
    slot = luaH_get(t, key)
    luaH_finishset L, t, key, slot, value
End Sub

' ltable.c:851  void luaH_setint (lua_State *L, Table *t, lua_Integer key,
'                                  TValue *value)
Public Sub luaH_setint(ByVal L As Long, ByVal t As Long, ByVal key As Long, ByVal value As Long)
    luaH_setint64 L, t, I64FromLong(key), value
End Sub

Public Sub luaH_setint64(ByVal L As Long, ByVal t As Long, ByVal key As Currency, ByVal value As Long)
    Dim p As Long
    Dim k(0 To TV_SIZE - 1) As Byte
    p = luaH_getint64(t, key)
    If isabstkey(p) Then
        setivalue64 VarPtr(k(0)), key
        luaH_newkey L, t, VarPtr(k(0)), value
    Else
        setobj2t L, p, value
    End If
End Sub

'--- length ('#') --------------------------------------------------------------

' ltable.c:876  static lua_Unsigned hash_search (Table *t, lua_Unsigned j)
Private Function hash_search(ByVal t As Long, ByVal j As Long) As Long
    Dim i As Long
    Dim m As Long

    If j = 0 Then j = 1                                ' j + 1 is present
    Do
        i = j                                          ' i is present
        If U32Cmp(j, U32Div(LUA_MAXINTEGER, 2)) <= 0 Then
            j = U32Shl(j, 1)
        Else
            j = LUA_MAXINTEGER
            If isempty(luaH_getint(t, j)) Then Exit Do ' j is absent
            hash_search = j                             ' weird case
            Exit Function
        End If
    Loop While Not isempty(luaH_getint(t, j))
    ' i < j, t[i] present, t[j] absent
    Do While U32Cmp(SubW32(j, i), 1) > 0
        m = U32Shr(AddW32(i, j), 1)
        If isempty(luaH_getint(t, m)) Then j = m Else i = m
    Loop
    hash_search = i
End Function

' ltable.c:901  static unsigned int binsearch (const TValue *array,
'                                               unsigned int i, unsigned int j)
Private Function binsearch(ByVal arr As Long, ByVal i As Long, ByVal j As Long) As Long
    Dim m As Long
    Do While U32Cmp(SubW32(j, i), 1) > 0
        m = U32Shr(AddW32(i, j), 1)
        If isempty(arr + (m - 1) * TV_SIZE) Then j = m Else i = m
    Loop
    binsearch = i
End Function

' ltable.c:944  lua_Unsigned luaH_getn (Table *t)
Public Function luaH_getn(ByVal t As Long) As Long
    Dim limit As Long
    Dim boundary As Long
    Dim arr As Long

    arr = MemGetLong(t + TB_ARRAY)
    limit = MemGetLong(t + TB_ALIMIT)
    If limit > 0 Then
        If isempty(arr + (limit - 1) * TV_SIZE) Then      ' (1)?
            If limit >= 2 Then
                If Not isempty(arr + (limit - 2) * TV_SIZE) Then
                    ' limit-1 is a boundary; can it be a new limit?
                    If ispow2realasize(t) And Not ispow2(limit - 1) Then
                        MemPutLong t + TB_ALIMIT, limit - 1
                        setnorealasize t
                    End If
                    luaH_getn = limit - 1
                    Exit Function
                End If
            End If
            boundary = binsearch(arr, 0, limit)
            If ispow2realasize(t) And U32Cmp(boundary, U32Shr(luaH_realasize(t), 1)) > 0 Then
                MemPutLong t + TB_ALIMIT, boundary
                setnorealasize t
            End If
            luaH_getn = boundary
            Exit Function
        End If
    End If

    ' 'limit' is zero or present in table
    If Not limitequalsasize(t) Then                     ' (2)?
        If isempty(arr + limit * TV_SIZE) Then        ' limit+1 empty?
            luaH_getn = limit
            Exit Function
        End If
        limit = luaH_realasize(t)
        If isempty(arr + (limit - 1) * TV_SIZE) Then  ' last element empty?
            boundary = binsearch(arr, MemGetLong(t + TB_ALIMIT), limit)
            MemPutLong t + TB_ALIMIT, boundary
            luaH_getn = boundary
            Exit Function
        End If
    End If

    ' (3) limit is the last element and is zero or present
    If isdummy(t) Or isempty(luaH_getint(t, AddW32(limit, 1))) Then
        luaH_getn = limit                               ' limit+1 absent
    Else
        luaH_getn = hash_search(t, limit)
    End If
End Function

'--- 32-bit helpers ------------------------------------------------------------

' A 32-bit And with an already computed mask (VB6's And is bitwise anyway).
Private Function And32(ByVal a As Long, ByVal b As Long) As Long
    And32 = a And b
End Function
