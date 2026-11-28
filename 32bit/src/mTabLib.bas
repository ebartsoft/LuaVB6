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
Private Function aux_getn(ByVal L As Long, ByVal n As Long, ByVal w As Long) As Long
    checktab L, n, w Or TAB_L
    aux_getn = luaL_len(L, n)
End Function

'--- insert / remove / move -----------------------------------------------------

' ltablib.c:61  static int tinsert (lua_State *L)
Private Function tinsert(ByVal L As Long) As Long
    Dim pos As Long
    Dim e As Long
    Dim i As Long

    e = aux_getn(L, 1, TAB_RW)
    e = AddW32(e, 1)
    Select Case lua_gettop(L)
        Case 2
            pos = e
        Case 3
            pos = luaL_checkinteger(L, 2)
            luaL_argcheck L, (pos >= 1 And pos <= e), 2, _
                           AllocCStringA("position out of bounds")
            i = e
            Do While i > pos
                lua_geti L, 1, i - 1
                lua_seti L, 1, i
                i = i - 1
            Loop
        Case Else
            tinsert = luaL_error(L, "wrong number of arguments to 'insert'")
            Exit Function
    End Select
    lua_seti L, 1, pos
    tinsert = 0
End Function

' ltablib.c:91  static int tremove (lua_State *L)
Private Function tremove(ByVal L As Long) As Long
    Dim sz As Long
    Dim pos As Long

    sz = aux_getn(L, 1, TAB_RW)
    pos = luaL_optinteger(L, 2, sz)
    If pos <> sz Then
        luaL_argcheck L, (pos >= 1 And pos <= sz + 1), 2, _
                       AllocCStringA("position out of bounds")
    End If
    lua_geti L, 1, pos
    Do While pos < sz
        lua_geti L, 1, pos + 1
        lua_seti L, 1, pos
        pos = pos + 1
    Loop
    lua_pushnil L
    lua_seti L, 1, pos
    tremove = 1
End Function

' ltablib.c:115  static int tmove (lua_State *L)
Private Function tmove(ByVal L As Long) As Long
    Dim f As Long
    Dim e As Long
    Dim t As Long
    Dim tt As Long
    Dim n As Long
    Dim i As Long
    Dim ascending As Boolean

    f = luaL_checkinteger(L, 2)
    e = luaL_checkinteger(L, 3)
    t = luaL_checkinteger(L, 4)
    If lua_isnoneornil(L, 5) = 0 Then tt = 5 Else tt = 1
    checktab L, 1, TAB_R
    checktab L, tt, TAB_W
    If e >= f Then
        luaL_argcheck L, (f > 0 Or (e - f) < LUA_MAXINTEGER), 3, _
                       AllocCStringA("too many elements to move")
        n = e - f + 1
        luaL_argcheck L, (t <= LUA_MAXINTEGER - n + 1), 4, _
                       AllocCStringA("destination wrap around")
        ascending = (t > e Or t <= f Or (tt <> 1 And lua_compare(L, 1, tt, LUA_OPEQ) = 0))
        If ascending Then
            i = 0
            Do While i < n
                lua_geti L, 1, f + i
                lua_seti L, tt, t + i
                i = i + 1
            Loop
        Else
            i = n - 1
            Do While i >= 0
                lua_geti L, 1, f + i
                lua_seti L, tt, t + i
                i = i - 1
            Loop
        End If
    End If
    lua_pushvalue L, tt
    tmove = 1
End Function

'--- concat / pack / unpack -----------------------------------------------------

' ltablib.c:147  static void addfield (lua_State *L, luaL_Buffer *b, lua_Integer i)
Private Sub addfield(ByVal L As Long, ByVal b As Long, ByVal i As Long)
    lua_geti L, 1, i
    If lua_isstring(L, -1) = 0 Then
        luaL_error2 L, "invalid value (%s) at index %d in table for 'concat'", _
                    CStringA(luaL_typename(L, -1)), i
    End If
    luaL_addvalue b
End Sub

' ltablib.c:156  static int tconcat (lua_State *L)
Private Function tconcat(ByVal L As Long) As Long
    Dim b As Long
    Dim last As Long
    Dim sep As Long
    Dim lsep As Long
    Dim i As Long

    last = aux_getn(L, 1, TAB_R)
    lsep = 0
    sep = luaL_optlstring(L, 2, AllocCStringA(""), VarPtr(lsep))
    i = luaL_optinteger(L, 3, 1)
    last = luaL_optinteger(L, 4, last)
    b = MemAllocZero(528)
    luaL_buffinit L, b
    Do While i < last
        addfield L, b, i
        luaL_addlstring b, sep, lsep
        i = i + 1
    Loop
    If i = last Then addfield L, b, i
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
    Dim i As Long
    Dim e As Long

    i = luaL_optinteger(L, 2, 1)
    If lua_isnoneornil(L, 3) <> 0 Then
        e = luaL_len(L, 1)
    Else
        e = luaL_checkinteger(L, 3)
    End If
    If i > e Then
        tunpack = 0
        Exit Function
    End If
    n = e - i
    n = n + 1
    If n >= INT_MAX Then
        tunpack = luaL_error(L, "too many results to unpack")
        Exit Function
    End If
    If lua_checkstack(L, n) = 0 Then
        tunpack = luaL_error(L, "too many results to unpack")
        Exit Function
    End If
    Do While i < e
        lua_geti L, 1, i
        i = i + 1
    Loop
    lua_geti L, 1, e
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
    Dim n As Long
    n = aux_getn(L, 1, TAB_RW)
    If n > 1 Then
        luaL_argcheck L, (n < INT_MAX), 1, AllocCStringA("array too big")
        If lua_isnoneornil(L, 2) = 0 Then
            luaL_checktype L, 2, LUA_TFUNCTION
        End If
        lua_settop L, 2
        auxsort L, 1, n, 0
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
