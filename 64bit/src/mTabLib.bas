Attribute VB_Name = "mTabLib"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\ltablib.c (430 lines)
' Header : lualib.h
' Role   : Table manipulation library
' Status : COMPLETE (verified by TestTableLib)
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'===============================================================================
Option Explicit

Private Const TAB_R As Long = 1
Private Const TAB_W As Long = 2
Private Const TAB_L As Long = 4
Private Const TAB_RW As Long = 3
Private Const RANLIMIT As Long = 100
Private Const INT_MAX As Long = 2147483647

'--- helpers --------------------------------------------------------------------

' ltablib.c:36  static int checkfield (lua_State *L, const char *key, int n)
Private Function checkfield(ByVal L As Long, ByVal key As Long, ByVal n As Long) As Boolean
    lua_pushstring L, key
    checkfield = (lua_rawget(L, -n) <> LUA_TNIL)
End Function

' ltablib.c:46  static void checktab (lua_State *L, int arg, int what)
Private Sub checktab(ByVal L As Long, ByVal arg As Long, ByVal what As Long)
    Dim n As Long
    Dim nm As Long
    If lua_type(L, arg) = LUA_TTABLE Then Exit Sub
    n = 1
    If lua_getmetatable(L, arg) = 1 Then
        If (what And TAB_R) = 0 Then GoTo nextCheck
        n = n + 1
        nm = AllocCStringA("__index")
        If checkfield(L, nm, n) = False Then
            MemFree nm
            GoTo fail
        End If
        MemFree nm
nextCheck:
        If (what And TAB_W) = 0 Then GoTo nextCheck2
        n = n + 1
        nm = AllocCStringA("__newindex")
        If checkfield(L, nm, n) = False Then
            MemFree nm
            GoTo fail
        End If
        MemFree nm
nextCheck2:
        If (what And TAB_L) = 0 Then GoTo ok
        n = n + 1
        nm = AllocCStringA("__len")
        If checkfield(L, nm, n) = False Then
            MemFree nm
            GoTo fail
        End If
        MemFree nm
ok:
        lua_pop L, n
        Exit Sub
    End If
fail:
    luaL_checktype L, arg, LUA_TTABLE
End Sub

' #define aux_getn(L,n,w) (checktab, luaL_len)
Private Function aux_getn(ByVal L As Long, ByVal n As Long, ByVal w As Long) As Currency
    checktab L, n, w Or TAB_L
    aux_getn = luaL_len64(L, n)
End Function

'--- insert / remove / move -----------------------------------------------------

' ltablib.c:61  static int tinsert (lua_State *L)
Private Function tinsert(ByVal L As Long) As Long
    Dim pos As Currency
    Dim e As Currency
    Dim i As Currency

    e = I64Add(aux_getn(L, 1, TAB_RW), I64One())
    Select Case lua_gettop(L)
        Case 2
            pos = e
        Case 3
            pos = luaL_checkinteger64(L, 2)
            luaL_argcheck L, (I64Cmp(pos, I64One()) >= 0 And I64Cmp(pos, e) <= 0), 2, _
                           AllocCStringA("position out of bounds")
            i = e
            Do While I64Cmp(i, pos) > 0
                lua_geti64 L, 1, I64Sub(i, I64One())
                lua_seti64 L, 1, i
                i = I64Sub(i, I64One())
            Loop
        Case Else
            tinsert = luaL_error(L, "wrong number of arguments to 'insert'")
            Exit Function
    End Select
    lua_seti64 L, 1, pos
    tinsert = 0
End Function

' ltablib.c:91  static int tremove (lua_State *L)
Private Function tremove(ByVal L As Long) As Long
    Dim sz As Currency
    Dim pos As Currency

    sz = aux_getn(L, 1, TAB_RW)
    pos = luaL_optinteger64(L, 2, sz)
    If Not I64Eq(pos, sz) Then
        luaL_argcheck L, (I64Cmp(pos, I64One()) >= 0 And _
                          I64Cmp(pos, I64Add(sz, I64One())) <= 0), 2, _
                       AllocCStringA("position out of bounds")
    End If
    lua_geti64 L, 1, pos
    Do While I64Cmp(pos, sz) < 0
        lua_geti64 L, 1, I64Add(pos, I64One())
        lua_seti64 L, 1, pos
        pos = I64Add(pos, I64One())
    Loop
    lua_pushnil L
    lua_seti64 L, 1, pos
    tremove = 1
End Function

' ltablib.c:115  static int tmove (lua_State *L)
Private Function tmove(ByVal L As Long) As Long
    Dim f As Currency
    Dim e As Currency
    Dim t As Currency
    Dim tt As Long
    Dim n As Currency
    Dim i As Currency
    Dim ascending As Boolean

    f = luaL_checkinteger64(L, 2)
    e = luaL_checkinteger64(L, 3)
    t = luaL_checkinteger64(L, 4)
    If lua_isnoneornil(L, 5) = 0 Then tt = 5 Else tt = 1
    checktab L, 1, TAB_R
    checktab L, tt, TAB_W
    If I64Cmp(e, f) >= 0 Then
        luaL_argcheck L, (I64Cmp(f, I64One()) > 0 Or _
                          I64Cmp(I64Sub(e, f), LUA_MAXINTEGER64()) < 0), 3, _
                       AllocCStringA("too many elements to move")
        n = I64Add(I64Sub(e, f), I64One())
        luaL_argcheck L, (I64Cmp(t, I64Add(I64Sub(LUA_MAXINTEGER64(), n), I64One())) <= 0), 4, _
                       AllocCStringA("destination wrap around")
        ascending = (I64Cmp(t, e) > 0 Or I64Cmp(t, f) <= 0 Or _
                     (tt <> 1 And lua_compare(L, 1, tt, LUA_OPEQ) = 0))
        If ascending Then
            i = I64Zero()
            Do While I64Cmp(i, n) < 0
                lua_geti64 L, 1, I64Add(f, i)
                lua_seti64 L, tt, I64Add(t, i)
                i = I64Add(i, I64One())
            Loop
        Else
            i = I64Sub(n, I64One())
            Do While Not I64IsNeg(i)
                lua_geti64 L, 1, I64Add(f, i)
                lua_seti64 L, tt, I64Add(t, i)
                i = I64Sub(i, I64One())
            Loop
        End If
    End If
    lua_pushvalue L, tt
    tmove = 1
End Function

'--- concat / pack / unpack -----------------------------------------------------

' ltablib.c:147  static void addfield (lua_State *L, luaL_Buffer *b, lua_Integer i)
Private Sub addfield(ByVal L As Long, ByVal b As Long, ByVal i As Currency)
    lua_geti64 L, 1, i
    If lua_isstring(L, -1) = 0 Then
        luaL_error2 L, "invalid value (%s) at index %I in table for 'concat'", _
                    CStringA(luaL_typename(L, -1)), CCur(i)
    End If
    luaL_addvalue b
End Sub

' ltablib.c:156  static int tconcat (lua_State *L)
Private Function tconcat(ByVal L As Long) As Long
    Dim b As Long
    Dim last As Currency
    Dim sep As Long
    Dim lsep As Long
    Dim i As Currency

    last = aux_getn(L, 1, TAB_R)
    lsep = 0
    sep = luaL_optlstring(L, 2, AllocCStringA(""), VarPtr(lsep))
    i = luaL_optinteger64(L, 3, I64One())
    last = luaL_optinteger64(L, 4, last)
    b = MemAllocZero(528)
    luaL_buffinit L, b
    Do While I64Cmp(i, last) < 0
        addfield L, b, i
        luaL_addlstring b, sep, lsep
        i = I64Add(i, I64One())
    Loop
    If I64Eq(i, last) Then addfield L, b, i
    luaL_pushresult b
    MemFree b
    tconcat = 1
End Function

' ltablib.c:181  static int tpack (lua_State *L)
Private Function tpack(ByVal L As Long) As Long
    Dim i As Long
    Dim n As Long
    n = lua_gettop(L)
    lua_createtable L, n, 1
    lua_insert L, 1
    i = n
    Do While i >= 1
        lua_seti L, 1, i
        i = i - 1
    Loop
    lua_pushinteger L, n
    lua_setfield L, 1, AllocCStringA("n")
    tpack = 1
End Function

' ltablib.c:194  static int tunpack (lua_State *L)
Private Function tunpack(ByVal L As Long) As Long
    Dim n As Long
    Dim i As Currency
    Dim e As Currency
    Dim cnt As Currency

    i = luaL_optinteger64(L, 2, I64One())
    If lua_isnoneornil(L, 3) <> 0 Then
        e = luaL_len64(L, 1)
    Else
        e = luaL_checkinteger64(L, 3)
    End If
    If I64Cmp(i, e) > 0 Then
        tunpack = 0
        Exit Function
    End If
    cnt = I64Add(I64Sub(e, i), I64One())
    If I64Cmp(cnt, I64FromLong(INT_MAX)) >= 0 Then
        tunpack = luaL_error(L, "too many results to unpack")
        Exit Function
    End If
    n = I64Lo(cnt)
    If lua_checkstack(L, n) = 0 Then
        tunpack = luaL_error(L, "too many results to unpack")
        Exit Function
    End If
    Do While I64Cmp(i, e) < 0
        lua_geti64 L, 1, i
        i = I64Add(i, I64One())
    Loop
    lua_geti64 L, 1, e
    tunpack = n
End Function

'--- quicksort ------------------------------------------------------------------

Private Function l_randomizePivot() As Long
    l_randomizePivot = (crt_clock() Xor crt_time(0)) And &H7FFFFFFF
End Function

' ltablib.c:265  static void set2 (lua_State *L, IdxT i, IdxT j)
Private Sub set2(ByVal L As Long, ByVal i As Long, ByVal j As Long)
    lua_seti L, 1, i
    lua_seti L, 1, j
End Sub

' ltablib.c:275  static int sort_comp (lua_State *L, int a, int b)
Private Function sort_comp(ByVal L As Long, ByVal a As Long, ByVal b As Long) As Boolean
    Dim res As Boolean
    If lua_isnil(L, 2) <> 0 Then
        sort_comp = (lua_compare(L, a, b, LUA_OPLT) <> 0)
    Else
        lua_pushvalue L, 2
        lua_pushvalue L, a - 1
        lua_pushvalue L, b - 2
        lua_call L, 2, 1
        res = (lua_toboolean(L, -1) <> 0)
        lua_pop L, 1
        sort_comp = res
    End If
End Function

' ltablib.c:298  static IdxT partition (lua_State *L, IdxT lo, IdxT up)
Private Function partition(ByVal L As Long, ByVal lo As Long, ByVal up As Long) As Long
    Dim i As Long
    Dim j As Long

    i = lo
    j = up - 1
    Do
        Do
            i = i + 1
            lua_geti L, 1, i
            If Not sort_comp(L, -1, -2) Then Exit Do
            If i = up - 1 Then
                luaL_error L, "invalid order function for sorting"
            End If
            lua_pop L, 1
        Loop
        Do
            j = j - 1
            lua_geti L, 1, j
            If Not sort_comp(L, -3, -1) Then Exit Do
            If j < i Then
                luaL_error L, "invalid order function for sorting"
            End If
            lua_pop L, 1
        Loop
        If j < i Then
            lua_pop L, 1
            set2 L, up - 1, i
            partition = i
            Exit Function
        End If
        set2 L, i, j
    Loop
End Function

' ltablib.c:334  static IdxT choosePivot (IdxT lo, IdxT up, unsigned int rnd)
Private Function choosePivot(ByVal lo As Long, ByVal up As Long, ByVal rnd As Long) As Long
    Dim r4 As Long
    r4 = (up - lo) \ 4
    choosePivot = (rnd Mod (r4 * 2)) + (lo + r4)
End Function

' ltablib.c:345  static void auxsort (lua_State *L, IdxT lo, IdxT up,
'                                      unsigned int rnd)
Private Sub auxsort(ByVal L As Long, ByVal lo As Long, ByVal up As Long, ByVal rnd As Long)
    Dim p As Long
    Dim n As Long

    Do While lo < up
        lua_geti L, 1, lo
        lua_geti L, 1, up
        If sort_comp(L, -1, -2) Then
            set2 L, lo, up
        Else
            lua_pop L, 2
        End If
        If up - lo = 1 Then Exit Sub

        If up - lo < RANLIMIT Or rnd = 0 Then
            p = (lo + up) \ 2
        Else
            p = choosePivot(lo, up, rnd)
        End If

        lua_geti L, 1, p
        lua_geti L, 1, lo
        If sort_comp(L, -2, -1) Then
            set2 L, p, lo
        Else
            lua_pop L, 1
            lua_geti L, 1, up
            If sort_comp(L, -1, -2) Then
                set2 L, p, up
            Else
                lua_pop L, 2
            End If
        End If
        If up - lo = 2 Then Exit Sub

        lua_geti L, 1, p
        lua_pushvalue L, -1
        lua_geti L, 1, up - 1
        set2 L, p, up - 1
        p = partition(L, lo, up)
        If p - lo < up - p Then
            auxsort L, lo, p - 1, rnd
            n = p - lo
            lo = p + 1
        Else
            auxsort L, p + 1, up, rnd
            n = up - p
            up = p - 1
        End If
        If (up - lo) \ 128 > n Then rnd = l_randomizePivot()
    Loop
End Sub

' ltablib.c:399  static int sort (lua_State *L)
Private Function sortTable(ByVal L As Long) As Long
    Dim n As Currency
    n = aux_getn(L, 1, TAB_RW)
    If I64Cmp(n, I64One()) > 0 Then
        luaL_argcheck L, (I64Cmp(n, I64FromLong(INT_MAX)) < 0), 1, AllocCStringA("array too big")
        If lua_isnoneornil(L, 2) = 0 Then
            luaL_checktype L, 2, LUA_TFUNCTION
        End If
        lua_settop L, 2
        auxsort L, 1, I64Lo(n), 0
    End If
    sortTable = 0
End Function

'--- library registration -------------------------------------------------------

' ltablib.c:426  LUAMOD_API int luaopen_table (lua_State *L)
Public Function luaopen_table(ByVal L As Long) As Long
    Dim regs(0 To 15) As Long
    Dim i As Long

    regs(0) = AllocCStringA("concat"): regs(1) = FnPtr(AddressOf tconcat)
    regs(2) = AllocCStringA("insert"): regs(3) = FnPtr(AddressOf tinsert)
    regs(4) = AllocCStringA("pack"): regs(5) = FnPtr(AddressOf tpack)
    regs(6) = AllocCStringA("unpack"): regs(7) = FnPtr(AddressOf tunpack)
    regs(8) = AllocCStringA("remove"): regs(9) = FnPtr(AddressOf tremove)
    regs(10) = AllocCStringA("move"): regs(11) = FnPtr(AddressOf tmove)
    regs(12) = AllocCStringA("sort"): regs(13) = FnPtr(AddressOf sortTable)

    luaL_checkversion_ L, CDbl(LUA_VERSION_NUM), LUAL_NUMSIZES
    lua_createtable L, 0, 7
    luaL_setfuncs L, VarPtr(regs(0)), 0
    For i = 0 To 12 Step 2
        MemFree regs(i)
    Next i
    luaopen_table = 1
End Function
