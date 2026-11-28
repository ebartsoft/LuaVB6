Attribute VB_Name = "mStrLib"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\lstrlib.c (1874 lines)
' Header : lualib.h
' Role   : String library: basic operations, patterns, format, pack/unpack
' Status : COMPLETE (verified by TestStrLib)
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'
' Layout notes
' ------------
'   luaL_Buffer       : raw 528-byte block (see mAuxlib)
'   MatchState        : raw 280-byte block
'       +0 src_init, +4 src_end, +8 p_end, +12 L, +16 matchdepth,
'       +20 level, +24 capture[32] (each {init, len}, 8 bytes)
'   GMatchState       : raw 292-byte block
'       +0 src, +4 p, +8 lastmatch, +12 MatchState
'   Header (pack)     : raw 12-byte block { L, islittle, maxalign }
'   str_Writer        : raw 532-byte block { init, luaL_Buffer }
'
' The C goto-based tail recursion in 'match' is kept as a loop; only genuinely
' nested cases (captures, expansions, '%b', '%f', back-references) recurse, so
' matchdepth retains the same meaning as in the C implementation.
'
' Function checklist (source line, C name):
'   [x]    55  str_len          [x]   100  str_sub
'   [x]   112  str_reverse      [x]   124  str_lower
'   [x]   137  str_upper        [x]   150  str_rep
'   [x]   177  str_byte         [x]   195  str_char
'   [x]   233  str_dump         [x]   264  tonum
'   [x]   277  trymt            [x]   288  arith (+ add/sub/mul/mod/pow/div/idiv/unm)
'   [x]   386  check_capture    [x]   395  capture_to_close
'   [x]   403  classend         [x]   427  match_class
'   [x]   447  matchbracketclass [x]  470  singlematch
'   [x]   486  matchbalance     [x]   506  max_expand
'   [x]   521  min_expand       [x]   534  start_capture
'   [x]   548  end_capture      [x]   559  match_capture
'   [x]   570  match            [x]   673  lmemfind
'   [x]   702  get_onecapture   [x]   725  push_onecapture
'   [x]   735  push_captures    [x]   746  nospecials
'   [x]   757  prepstate        [x]   767  reprepstate
'   [x]   773  str_find_aux     [x]   819  str_find
'   [x]   824  str_match        [x]   838  gmatch_aux
'   [x]   854  gmatch           [x]   871  add_s
'   [x]   906  add_value        [x]   942  str_gsub
'   [x]  1016  adddigit         [x]  1024  num2straux
'   [x]  1056  lua_number2strx [x]  1122  addquoted
'   [x]  1151  quotefloat       [x]  1175  addliteral
'   [x]  1210  get2digits       [x]  1225  checkformat
'   [x]  1245  getformat        [x]  1263  addlenmod (no-op on this profile)
'   [x]  1273  str_format       [x]  1447  getnum
'   [x]  1466  getnumlimit      [x]  1478  initheader
'   [x]  1488  getoption        [x]  1541  getdetails
'   [x]  1568  packint          [x]  1589  copywithendian
'   [x]  1601  str_pack         [x]  1700  str_packsize
'   [x]  1728  unpackint        [x]  1754  str_unpack
'   [x]  1852  createmetatable  [x]  1869  luaopen_string
'===============================================================================
Option Explicit

Private Const LUA_MAXCAPTURES As Long = 32
Private Const MAXCCALLS As Long = 200
Private Const L_ESC As Long = 37              ' '%'
Private Const SPECIALS As String = "^$*+?.([%-"
Private Const MAXSIZE As Long = 2147483647

' Cached "I64" length modifier for addlenmod.
Private m_pInt64FmtLen As Long

' MatchState
Private Const MS_SRC_INIT As Long = 0
Private Const MS_SRC_END As Long = 4
Private Const MS_P_END As Long = 8
Private Const MS_L As Long = 12
Private Const MS_MATCHDEPTH As Long = 16
Private Const MS_LEVEL As Long = 20
Private Const MS_CAP As Long = 24
Private Const CAP_UNFINISHED As Long = -1
Private Const CAP_POSITION As Long = -2
Private Const MS_SIZE As Long = 24 + LUA_MAXCAPTURES * 8

' GMatchState
Private Const GM_SRC As Long = 0
Private Const GM_P As Long = 4
Private Const GM_LAST As Long = 8
Private Const GM_MS As Long = 12
Private Const GM_SIZE As Long = 12 + MS_SIZE

' Header (pack)
Private Const HD_L As Long = 0
Private Const HD_ISLITTLE As Long = 4
Private Const HD_MAXALIGN As Long = 8
Private Const HD_SIZE As Long = 12

' str_Writer
Private Const SW_INIT As Long = 0
Private Const SW_B As Long = 4
Private Const SW_SIZE As Long = 4 + 528

' KOption
Private Const Kint As Long = 0
Private Const Kuint As Long = 1
Private Const Kfloat As Long = 2
Private Const Knumber As Long = 3
Private Const Kdouble As Long = 4
Private Const Kchar As Long = 5
Private Const Kstring As Long = 6
Private Const Kzstr As Long = 7
Private Const Kpadding As Long = 8
Private Const Kpaddalign As Long = 9
Private Const Knop As Long = 10

Private Const MAX_ITEM As Long = 120
Private Const MAX_ITEMF As Long = 418            ' 110 + DBL_MAX_10_EXP (308)
Private Const MAX_FORMAT As Long = 32
Private Const MAXINTSIZE As Long = 16
' lstrlib.c:1405  #define SZINT  ((int)sizeof(lua_Integer))
Private Const SZINT As Long = 8

'--- small helpers --------------------------------------------------------------

' C locale character predicates (mCtype exposes only part of <ctype.h>).
Private Function isCtrl(ByVal c As Long) As Boolean
    isCtrl = (c < 32 Or c = 127)
End Function

Private Function isGraph(ByVal c As Long) As Boolean
    isGraph = (c >= 33 And c <= 126)
End Function

Private Function isLower(ByVal c As Long) As Boolean
    isLower = (c >= 97 And c <= 122)
End Function

Private Function isUpper(ByVal c As Long) As Boolean
    isUpper = (c >= 65 And c <= 90)
End Function

Private Function isAlpha(ByVal c As Long) As Boolean
    isAlpha = (isLower(c) Or isUpper(c))
End Function

Private Function isAlnum(ByVal c As Long) As Boolean
    isAlnum = (isAlpha(c) Or (c >= 48 And c <= 57))
End Function

Private Function isPunct(ByVal c As Long) As Boolean
    isPunct = (isGraph(c) And Not isAlnum(c))
End Function

Private Function isDigitCh(ByVal c As Long) As Boolean
    isDigitCh = (c >= 48 And c <= 57)
End Function

Private Function isXDigitCh(ByVal c As Long) As Boolean
    isXDigitCh = ((c >= 48 And c <= 57) Or (c >= 65 And c <= 70) Or _
                  (c >= 97 And c <= 102))
End Function

Private Function toLowerCh(ByVal c As Long) As Long
    If isUpper(c) Then toLowerCh = c + 32 Else toLowerCh = c
End Function

Private Function toUpperCh(ByVal c As Long) As Long
    If isLower(c) Then toUpperCh = c - 32 Else toUpperCh = c
End Function

Private Function NewBuffer() As Long
    NewBuffer = MemAllocZero(528)
End Function

Private Sub FreeBuffer(ByVal b As Long)
    If b <> 0 Then MemFree b
End Sub

' sprintf wrappers: keep the C format-string pointer alive for the call.
Private Function SprintfI4(ByVal buf As Long, ByVal f As String, ByVal v As Long) As Long
    Dim p As Long
    p = AllocCStringA(f)
    SprintfI4 = crt_sprintf_i4(buf, p, v)
    MemFree p
End Function

Private Function SprintfR8(ByVal buf As Long, ByVal f As String, ByVal v As Double) As Long
    Dim p As Long
    p = AllocCStringA(f)
    SprintfR8 = crt_sprintf_r8(buf, p, v)
    MemFree p
End Function

Private Function SprintfI8(ByVal buf As Long, ByVal f As String, ByVal v As Currency) As Long
    Dim p As Long
    p = AllocCStringA(f)
    SprintfI8 = crt_sprintf_i8(buf, p, v)
    MemFree p
End Function

' Cached "I64" length modifier for addlenmod.
Private Function Int64FmtLenPtr() As Long
    If m_pInt64FmtLen = 0 Then m_pInt64FmtLen = AllocCStringA("I64")
    Int64FmtLenPtr = m_pInt64FmtLen
End Function

Private Function SprintfPtr(ByVal buf As Long, ByVal f As String, ByVal v As Long) As Long
    Dim p As Long
    p = AllocCStringA(f)
    SprintfPtr = crt_sprintf_ptr(buf, p, v)
    MemFree p
End Function

' Add an ASCII string (no embedded zeros) to a buffer.
Private Sub addAscii(ByVal b As Long, ByVal s As String)
    Dim p As Long
    p = AllocCStringA(s)
    luaL_addlstring b, p, Len(s)
    MemFree p
End Sub

'--- basic string functions ----------------------------------------------------

' lstrlib.c:55  static int str_len (lua_State *L)
Private Function str_len(ByVal L As Long) As Long
    Dim lenVal As Long
    luaL_checklstring L, 1, VarPtr(lenVal)
    lua_pushinteger L, lenVal
    str_len = 1
End Function

' lstrlib.c:71  static size_t posrelatI (lua_Integer pos, size_t len)
Private Function posrelatI(ByVal pos As Long, ByVal lenVal As Long) As Long
    If pos > 0 Then
        posrelatI = pos
    ElseIf pos = 0 Then
        posrelatI = 1
    ElseIf pos < -lenVal Then
        posrelatI = 1
    Else
        posrelatI = lenVal + pos + 1
    End If
End Function

' lstrlib.c:87  static size_t getendpos (lua_State *L, int arg, lua_Integer def,
'                                        size_t len)
Private Function getendpos(ByVal L As Long, ByVal arg As Long, ByVal def As Long, _
                           ByVal lenVal As Long) As Long
    Dim pos As Long
    pos = luaL_optinteger(L, arg, def)
    If pos > lenVal Then
        getendpos = lenVal
    ElseIf pos >= 0 Then
        getendpos = pos
    ElseIf pos < -lenVal Then
        getendpos = 0
    Else
        getendpos = lenVal + pos + 1
    End If
End Function

' lstrlib.c:100  static int str_sub (lua_State *L)
Private Function str_sub(ByVal L As Long) As Long
    Dim lenVal As Long
    Dim s As Long
    Dim startPos As Long
    Dim endPos As Long
    lenVal = 0
    s = luaL_checklstring(L, 1, VarPtr(lenVal))
    startPos = posrelatI(luaL_checkinteger(L, 2), lenVal)
    endPos = getendpos(L, 3, -1, lenVal)
    If startPos <= endPos Then
        lua_pushlstring L, s + startPos - 1, (endPos - startPos) + 1
    Else
        lua_pushstring L, AllocCStringA("")
    End If
    str_sub = 1
End Function

' lstrlib.c:112  static int str_reverse (lua_State *L)
Private Function str_reverse(ByVal L As Long) As Long
    Dim lenVal As Long
    Dim i As Long
    Dim s As Long
    Dim b As Long
    Dim p As Long
    lenVal = 0
    s = luaL_checklstring(L, 1, VarPtr(lenVal))
    b = NewBuffer()
    p = luaL_buffinitsize(L, b, lenVal)
    For i = 0 To lenVal - 1
        MemPutByte p + i, MemGetByte(s + lenVal - i - 1)
    Next i
    luaL_pushresultsize b, lenVal
    FreeBuffer b
    str_reverse = 1
End Function

' lstrlib.c:124  static int str_lower (lua_State *L)
Private Function str_lower(ByVal L As Long) As Long
    Dim lenVal As Long
    Dim i As Long
    Dim s As Long
    Dim b As Long
    Dim p As Long
    lenVal = 0
    s = luaL_checklstring(L, 1, VarPtr(lenVal))
    b = NewBuffer()
    p = luaL_buffinitsize(L, b, lenVal)
    For i = 0 To lenVal - 1
        MemPutByte p + i, toLowerCh(MemGetByte(s + i))
    Next i
    luaL_pushresultsize b, lenVal
    FreeBuffer b
    str_lower = 1
End Function

' lstrlib.c:137  static int str_upper (lua_State *L)
Private Function str_upper(ByVal L As Long) As Long
    Dim lenVal As Long
    Dim i As Long
    Dim s As Long
    Dim b As Long
    Dim p As Long
    lenVal = 0
    s = luaL_checklstring(L, 1, VarPtr(lenVal))
    b = NewBuffer()
    p = luaL_buffinitsize(L, b, lenVal)
    For i = 0 To lenVal - 1
        MemPutByte p + i, toUpperCh(MemGetByte(s + i))
    Next i
    luaL_pushresultsize b, lenVal
    FreeBuffer b
    str_upper = 1
End Function

' lstrlib.c:150  static int str_rep (lua_State *L)
Private Function str_rep(ByVal L As Long) As Long
    Dim lenVal As Long
    Dim lsep As Long
    Dim s As Long
    Dim sep As Long
    Dim n As Long
    Dim totallen As Long
    Dim b As Long
    Dim p As Long
    lenVal = 0
    lsep = 0
    s = luaL_checklstring(L, 1, VarPtr(lenVal))
    n = luaL_checkinteger(L, 2)
    sep = luaL_optlstring(L, 3, AllocCStringA(""), VarPtr(lsep))
    If n <= 0 Then
        lua_pushstring L, AllocCStringA("")
    Else
        If lsep > 0 And lenVal > MAXSIZE - lsep Then
            str_rep = luaL_error(L, "resulting string too large")
            Exit Function
        End If
        If (lenVal + lsep) > (MAXSIZE \ n) Then
            str_rep = luaL_error(L, "resulting string too large")
            Exit Function
        End If
        totallen = n * lenVal + (n - 1) * lsep
        b = NewBuffer()
        p = luaL_buffinitsize(L, b, totallen)
        Do While n > 1
            If lenVal > 0 Then crt_memcpy p, s, lenVal
            p = p + lenVal
            If lsep > 0 Then
                crt_memcpy p, sep, lsep
                p = p + lsep
            End If
            n = n - 1
        Loop
        If lenVal > 0 Then crt_memcpy p, s, lenVal
        luaL_pushresultsize b, totallen
        FreeBuffer b
    End If
    str_rep = 1
End Function

' lstrlib.c:177  static int str_byte (lua_State *L)
Private Function str_byte(ByVal L As Long) As Long
    Dim lenVal As Long
    Dim s As Long
    Dim pi As Long
    Dim posi As Long
    Dim pose As Long
    Dim n As Long
    Dim i As Long
    lenVal = 0
    s = luaL_checklstring(L, 1, VarPtr(lenVal))
    pi = luaL_optinteger(L, 2, 1)
    posi = posrelatI(pi, lenVal)
    pose = getendpos(L, 3, pi, lenVal)
    If posi > pose Then
        str_byte = 0
        Exit Function
    End If
    If pose - posi >= 2147483647 Then
        str_byte = luaL_error(L, "string slice too long")
        Exit Function
    End If
    n = (pose - posi) + 1
    luaL_checkstack L, n, AllocCStringA("string slice too long")
    For i = 0 To n - 1
        lua_pushinteger L, MemGetByte(s + posi + i - 1)
    Next i
    str_byte = n
End Function

' lstrlib.c:195  static int str_char (lua_State *L)
Private Function str_char(ByVal L As Long) As Long
    Dim n As Long
    Dim i As Long
    Dim c As Long
    Dim b As Long
    Dim p As Long
    n = lua_gettop(L)
    b = NewBuffer()
    p = luaL_buffinitsize(L, b, n)
    For i = 1 To n
        c = luaL_checkinteger(L, i)
        luaL_argcheck L, U32LessEq(c, 255), i, AllocCStringA("value out of range")
        MemPutByte p + i - 1, c And &HFF
    Next i
    luaL_pushresultsize b, n
    FreeBuffer b
    str_char = 1
End Function

' lstrlib.c:222  static int writer (lua_State *L, const void *b, size_t size, void *ud)
Private Function strWriter(ByVal L As Long, ByVal data As Long, ByVal sz As Long, _
                           ByVal ud As Long) As Long
    If MemGetLong(ud + SW_INIT) = 0 Then
        MemPutLong ud + SW_INIT, 1
        luaL_buffinit L, ud + SW_B
    End If
    luaL_addlstring ud + SW_B, data, sz
    strWriter = 0
End Function

' lstrlib.c:233  static int str_dump (lua_State *L)
Private Function str_dump(ByVal L As Long) As Long
    Dim state As Long
    Dim strip As Long
    strip = lua_toboolean(L, 2)
    luaL_checktype L, 1, LUA_TFUNCTION
    lua_settop L, 1
    state = MemAllocZero(SW_SIZE)
    MemPutLong state + SW_INIT, 0
    If lua_dump(L, FnPtr(AddressOf strWriter), state, strip) <> 0 Then
        MemFree state
        str_dump = luaL_error(L, "unable to dump given function")
        Exit Function
    End If
    luaL_pushresult state + SW_B
    MemFree state
    str_dump = 1
End Function

'--- string arithmetic metamethods ---------------------------------------------

' lstrlib.c:264  static int tonum (lua_State *L, int arg)
Private Function tonum(ByVal L As Long, ByVal arg As Long) As Boolean
    Dim lenVal As Long
    Dim s As Long
    If lua_type(L, arg) = LUA_TNUMBER Then
        lua_pushvalue L, arg
        tonum = True
    Else
        lenVal = 0
        s = lua_tolstring(L, arg, VarPtr(lenVal))
        If s = 0 Then
            tonum = False
        Else
            tonum = (lua_stringtonumber(L, s) = lenVal + 1)
        End If
    End If
End Function

' lstrlib.c:277  static void trymt (lua_State *L, const char *mtname)
Private Sub trymt(ByVal L As Long, ByVal mtname As Long)
    lua_settop L, 2
    If lua_type(L, 2) = LUA_TSTRING Then
        luaL_error3 L, "attempt to %s a '%s' with a '%s'", mtname + 2, _
                    luaL_typename(L, -2), luaL_typename(L, -1)
    End If
    If luaL_getmetafield(L, 2, mtname) = 0 Then
        luaL_error3 L, "attempt to %s a '%s' with a '%s'", mtname + 2, _
                    luaL_typename(L, -2), luaL_typename(L, -1)
    End If
    lua_insert L, -3
    lua_call L, 2, 1
End Sub

' lstrlib.c:288  static int arith (lua_State *L, int op, const char *mtname)
Private Function arith(ByVal L As Long, ByVal op As Long, ByVal mtname As Long) As Long
    Dim ok As Boolean
    ok = False
    If tonum(L, 1) Then
        If tonum(L, 2) Then
            lua_arith L, op
            ok = True
        End If
    End If
    If Not ok Then trymt L, mtname
    arith = 1
End Function

Private Function arith_add(ByVal L As Long) As Long
    arith_add = arith(L, LUA_OPADD, AllocCStringA("__add"))
End Function

Private Function arith_sub(ByVal L As Long) As Long
    arith_sub = arith(L, LUA_OPSUB, AllocCStringA("__sub"))
End Function

Private Function arith_mul(ByVal L As Long) As Long
    arith_mul = arith(L, LUA_OPMUL, AllocCStringA("__mul"))
End Function

Private Function arith_mod(ByVal L As Long) As Long
    arith_mod = arith(L, LUA_OPMOD, AllocCStringA("__mod"))
End Function

Private Function arith_pow(ByVal L As Long) As Long
    arith_pow = arith(L, LUA_OPPOW, AllocCStringA("__pow"))
End Function

Private Function arith_div(ByVal L As Long) As Long
    arith_div = arith(L, LUA_OPDIV, AllocCStringA("__div"))
End Function

Private Function arith_idiv(ByVal L As Long) As Long
    arith_idiv = arith(L, LUA_OPIDIV, AllocCStringA("__idiv"))
End Function

Private Function arith_unm(ByVal L As Long) As Long
    arith_unm = arith(L, LUA_OPUNM, AllocCStringA("__unm"))
End Function

'--- pattern matching -----------------------------------------------------------

' lstrlib.c:386  static int check_capture (MatchState *ms, int l)
Private Function check_capture(ByVal ms As Long, ByVal l As Long) As Long
    l = l - Asc("1")
    If l < 0 Or l >= MemGetLong(ms + MS_LEVEL) Then
        check_capture = luaL_error1(MemGetLong(ms + MS_L), _
                    "invalid capture index %%%d", CStr(l + 1))
        Exit Function
    End If
    If MemGetLong(ms + MS_CAP + l * 8 + 4) = CAP_UNFINISHED Then
        check_capture = luaL_error1(MemGetLong(ms + MS_L), _
                    "invalid capture index %%%d", CStr(l + 1))
        Exit Function
    End If
    check_capture = l
End Function

' lstrlib.c:395  static int capture_to_close (MatchState *ms)
Private Function capture_to_close(ByVal ms As Long) As Long
    Dim level As Long
    level = MemGetLong(ms + MS_LEVEL) - 1
    Do While level >= 0
        If MemGetLong(ms + MS_CAP + level * 8 + 4) = CAP_UNFINISHED Then
            capture_to_close = level
            Exit Function
        End If
        level = level - 1
    Loop
    capture_to_close = luaL_error(MemGetLong(ms + MS_L), "invalid pattern capture")
End Function

' lstrlib.c:403  static const char *classend (MatchState *ms, const char *p)
Private Function classend(ByVal ms As Long, ByVal p As Long) As Long
    Dim pEnd As Long
    Dim c As Long
    pEnd = MemGetLong(ms + MS_P_END)
    c = MemGetByte(p)
    p = p + 1
    Select Case c
        Case L_ESC
            If p = pEnd Then
                classend = luaL_error(MemGetLong(ms + MS_L), _
                            "malformed pattern (ends with '%')")
                Exit Function
            End If
            classend = p + 1
        Case Asc("[")
            If MemGetByte(p) = Asc("^") Then p = p + 1
            Do
                If p = pEnd Then
                    classend = luaL_error(MemGetLong(ms + MS_L), _
                                "malformed pattern (missing ']')")
                    Exit Function
                End If
                c = MemGetByte(p)
                p = p + 1
                If c = L_ESC And p < pEnd Then p = p + 1
            Loop While MemGetByte(p) <> Asc("]")
            classend = p + 1
        Case Else
            classend = p
    End Select
End Function

' lstrlib.c:427  static int match_class (int c, int cl)
Private Function match_class(ByVal c As Long, ByVal cl As Long) As Long
    Dim res As Long
    Select Case toLowerCh(cl)
        Case Asc("a"): res = -CInt(isAlpha(c))
        Case Asc("c"): res = -CInt(isCtrl(c))
        Case Asc("d"): res = -CInt(isDigitCh(c))
        Case Asc("g"): res = -CInt(isGraph(c))
        Case Asc("l"): res = -CInt(isLower(c))
        Case Asc("p"): res = -CInt(isPunct(c))
        Case Asc("s"): res = -CInt(c = 32 Or (c >= 9 And c <= 13))
        Case Asc("u"): res = -CInt(isUpper(c))
        Case Asc("w"): res = -CInt(isAlnum(c))
        Case Asc("x"): res = -CInt(isXDigitCh(c))
        Case Asc("z"): res = -CInt(c = 0)
        Case Else
            If cl = c Then match_class = 1 Else match_class = 0
            Exit Function
    End Select
    If isLower(cl) Then
        match_class = -res
    Else
        match_class = res
    End If
End Function

' lstrlib.c:447  static int matchbracketclass (int c, const char *p, const char *ec)
Private Function matchbracketclass(ByVal c As Long, ByVal p As Long, ByVal ec As Long) As Long
    Dim sig As Long
    sig = 1
    If MemGetByte(p + 1) = Asc("^") Then
        sig = 0
        p = p + 1
    End If
    p = p + 1
    Do While p < ec
        If MemGetByte(p) = L_ESC Then
            p = p + 1
            If match_class(c, MemGetByte(p)) <> 0 Then
                matchbracketclass = sig
                Exit Function
            End If
        ElseIf MemGetByte(p + 1) = Asc("-") And (p + 2) < ec Then
            p = p + 2
            If MemGetByte(p - 2) <= c And c <= MemGetByte(p) Then
                matchbracketclass = sig
                Exit Function
            End If
        ElseIf MemGetByte(p) = c Then
            matchbracketclass = sig
            Exit Function
        End If
        p = p + 1
    Loop
    matchbracketclass = 1 - sig
End Function

' lstrlib.c:470  static int singlematch (MatchState *ms, const char *s,
'                                         const char *p, const char *ep)
Private Function singlematch(ByVal ms As Long, ByVal s As Long, ByVal p As Long, _
                             ByVal ep As Long) As Long
    Dim c As Long
    If s >= MemGetLong(ms + MS_SRC_END) Then
        singlematch = 0
        Exit Function
    End If
    c = MemGetByte(s)
    Select Case MemGetByte(p)
        Case Asc(".")
            singlematch = 1
        Case L_ESC
            singlematch = match_class(c, MemGetByte(p + 1))
        Case Asc("[")
            singlematch = matchbracketclass(c, p, ep - 1)
        Case Else
            If MemGetByte(p) = c Then singlematch = 1 Else singlematch = 0
    End Select
End Function

' lstrlib.c:486  static const char *matchbalance (MatchState *ms, const char *s,
'                                                  const char *p)
Private Function matchbalance(ByVal ms As Long, ByVal s As Long, ByVal p As Long) As Long
    Dim b As Long
    Dim e As Long
    Dim cont As Long
    If p >= MemGetLong(ms + MS_P_END) - 1 Then
        matchbalance = luaL_error(MemGetLong(ms + MS_L), _
                        "malformed pattern (missing arguments to '%b')")
        Exit Function
    End If
    If MemGetByte(s) <> MemGetByte(p) Then
        matchbalance = 0
        Exit Function
    End If
    b = MemGetByte(p)
    e = MemGetByte(p + 1)
    cont = 1
    s = s + 1
    Do While s < MemGetLong(ms + MS_SRC_END)
        If MemGetByte(s) = e Then
            cont = cont - 1
            If cont = 0 Then
                matchbalance = s + 1
                Exit Function
            End If
        ElseIf MemGetByte(s) = b Then
            cont = cont + 1
        End If
        s = s + 1
    Loop
    matchbalance = 0
End Function

Private Function max_expand(ByVal ms As Long, ByVal s As Long, ByVal p As Long, _
                            ByVal ep As Long) As Long
    Dim i As Long
    Dim res As Long
    i = 0
    Do While singlematch(ms, s + i, p, ep) <> 0
        i = i + 1
    Loop
    Do While i >= 0
        res = do_match(ms, s + i, ep + 1)
        If res <> 0 Then
            max_expand = res
            Exit Function
        End If
        i = i - 1
    Loop
    max_expand = 0
End Function

Private Function min_expand(ByVal ms As Long, ByVal s As Long, ByVal p As Long, _
                            ByVal ep As Long) As Long
    Dim res As Long
    Do
        res = do_match(ms, s, ep + 1)
        If res <> 0 Then
            min_expand = res
            Exit Function
        ElseIf singlematch(ms, s, p, ep) <> 0 Then
            s = s + 1
        Else
            min_expand = 0
            Exit Function
        End If
    Loop
End Function

Private Function start_capture(ByVal ms As Long, ByVal s As Long, ByVal p As Long, _
                               ByVal what As Long) As Long
    Dim res As Long
    Dim level As Long
    level = MemGetLong(ms + MS_LEVEL)
    If level >= LUA_MAXCAPTURES Then
        start_capture = luaL_error(MemGetLong(ms + MS_L), "too many captures")
        Exit Function
    End If
    MemPutLong ms + MS_CAP + level * 8, s
    MemPutLong ms + MS_CAP + level * 8 + 4, what
    MemPutLong ms + MS_LEVEL, level + 1
    res = do_match(ms, s, p)
    If res = 0 Then MemPutLong ms + MS_LEVEL, level
    start_capture = res
End Function

Private Function end_capture(ByVal ms As Long, ByVal s As Long, ByVal p As Long) As Long
    Dim l As Long
    Dim res As Long
    l = capture_to_close(ms)
    MemPutLong ms + MS_CAP + l * 8 + 4, s - MemGetLong(ms + MS_CAP + l * 8)
    res = do_match(ms, s, p)
    If res = 0 Then MemPutLong ms + MS_CAP + l * 8 + 4, CAP_UNFINISHED
    end_capture = res
End Function

Private Function match_capture(ByVal ms As Long, ByVal s As Long, ByVal l As Long) As Long
    Dim lenVal As Long
    Dim initP As Long
    l = check_capture(ms, l)
    lenVal = MemGetLong(ms + MS_CAP + l * 8 + 4)
    initP = MemGetLong(ms + MS_CAP + l * 8)
    If U32Cmp(MemGetLong(ms + MS_SRC_END) - s, lenVal) >= 0 Then
        If crt_memcmp(initP, s, lenVal) = 0 Then
            match_capture = s + lenVal
            Exit Function
        End If
    End If
    match_capture = 0
End Function

' lstrlib.c:570  static const char *match (MatchState *ms, const char *s,
'                                           const char *p)
Private Function do_match(ByVal ms As Long, ByVal s As Long, ByVal p As Long) As Long
    Dim depth As Long
    Dim pEnd As Long
    Dim srcEnd As Long
    Dim c As Long
    Dim esc As Long
    Dim ep As Long
    Dim res As Long
    Dim useDefault As Boolean
    Dim prev As Long

    depth = MemGetLong(ms + MS_MATCHDEPTH)
    If depth = 0 Then
        do_match = luaL_error(MemGetLong(ms + MS_L), "pattern too complex")
        Exit Function
    End If
    MemPutLong ms + MS_MATCHDEPTH, depth - 1

    pEnd = MemGetLong(ms + MS_P_END)
    srcEnd = MemGetLong(ms + MS_SRC_END)

    Do
        If p = pEnd Then Exit Do
        useDefault = False
        c = MemGetByte(p)

        If c = Asc("(") Then
            If MemGetByte(p + 1) = Asc(")") Then
                s = start_capture(ms, s, p + 2, CAP_POSITION)
            Else
                s = start_capture(ms, s, p + 1, CAP_UNFINISHED)
            End If
            Exit Do
        ElseIf c = Asc(")") Then
            s = end_capture(ms, s, p + 1)
            Exit Do
        ElseIf c = Asc("$") Then
            If (p + 1) <> pEnd Then
                useDefault = True
            Else
                If s <> srcEnd Then s = 0
                Exit Do
            End If
        ElseIf c = L_ESC Then
            esc = MemGetByte(p + 1)
            If esc = Asc("b") Then
                s = matchbalance(ms, s, p + 2)
                If s <> 0 Then
                    p = p + 4
                    GoTo ContinueLoop
                End If
                Exit Do
            ElseIf esc = Asc("f") Then
                p = p + 2
                If MemGetByte(p) <> Asc("[") Then
                    s = luaL_error(MemGetLong(ms + MS_L), _
                        "missing '[' after '%f' in pattern")
                    Exit Do
                End If
                ep = classend(ms, p)
                If s = MemGetLong(ms + MS_SRC_INIT) Then
                    prev = 0
                Else
                    prev = MemGetByte(s - 1)
                End If
                If matchbracketclass(prev, p, ep - 1) = 0 Then
                    If matchbracketclass(MemGetByte(s), p, ep - 1) <> 0 Then
                        p = ep
                        GoTo ContinueLoop
                    End If
                End If
                s = 0
                Exit Do
            ElseIf esc >= Asc("0") And esc <= Asc("9") Then
                s = match_capture(ms, s, esc)
                If s <> 0 Then
                    p = p + 2
                    GoTo ContinueLoop
                End If
                Exit Do
            Else
                useDefault = True
            End If
        Else
            useDefault = True
        End If

        If useDefault Then
            ep = classend(ms, p)
            If singlematch(ms, s, p, ep) = 0 Then
                c = MemGetByte(ep)
                If c = Asc("*") Or c = Asc("?") Or c = Asc("-") Then
                    p = ep + 1
                    GoTo ContinueLoop
                Else
                    s = 0
                    Exit Do
                End If
            Else
                Select Case MemGetByte(ep)
                    Case Asc("?")
                        res = do_match(ms, s + 1, ep + 1)
                        If res <> 0 Then
                            s = res
                        Else
                            p = ep + 1
                            GoTo ContinueLoop
                        End If
                    Case Asc("+")
                        s = s + 1
                        s = max_expand(ms, s, p, ep)
                    Case Asc("*")
                        s = max_expand(ms, s, p, ep)
                    Case Asc("-")
                        s = min_expand(ms, s, p, ep)
                    Case Else
                        s = s + 1
                        p = ep
                        GoTo ContinueLoop
                End Select
                Exit Do
            End If
        End If
ContinueLoop:
    Loop

    MemPutLong ms + MS_MATCHDEPTH, depth
    do_match = s
End Function

' lstrlib.c:673  static const char *lmemfind (const char *s1, size_t l1,
'                                               const char *s2, size_t l2)
Private Function lmemfind(ByVal s1 As Long, ByVal l1 As Long, _
                          ByVal s2 As Long, ByVal l2 As Long) As Long
    Dim initP As Long
    If l2 = 0 Then
        lmemfind = s1
        Exit Function
    End If
    If l2 > l1 Then
        lmemfind = 0
        Exit Function
    End If
    l2 = l2 - 1
    l1 = l1 - l2
    Do While l1 > 0
        initP = crt_memchr(s1, MemGetByte(s2), l1)
        If initP = 0 Then Exit Do
        initP = initP + 1
        If crt_memcmp(initP, s2 + 1, l2) = 0 Then
            lmemfind = initP - 1
            Exit Function
        End If
        l1 = l1 - (initP - s1)
        s1 = initP
    Loop
    lmemfind = 0
End Function

' lstrlib.c:702  static size_t get_onecapture (MatchState *ms, int i,
'                                    const char *s, const char *e, const char **cap)
Private Function get_onecapture(ByVal ms As Long, ByVal i As Long, ByVal s As Long, _
                                ByVal e As Long, ByRef cap As Long) As Long
    Dim capl As Long
    If i >= MemGetLong(ms + MS_LEVEL) Then
        If i <> 0 Then
            get_onecapture = luaL_error1(MemGetLong(ms + MS_L), _
                        "invalid capture index %%%d", CStr(i + 1))
            Exit Function
        End If
        cap = s
        get_onecapture = e - s
    Else
        capl = MemGetLong(ms + MS_CAP + i * 8 + 4)
        cap = MemGetLong(ms + MS_CAP + i * 8)
        If capl = CAP_UNFINISHED Then
            get_onecapture = luaL_error(MemGetLong(ms + MS_L), "unfinished capture")
            Exit Function
        ElseIf capl = CAP_POSITION Then
            lua_pushinteger MemGetLong(ms + MS_L), _
                (MemGetLong(ms + MS_CAP + i * 8) - MemGetLong(ms + MS_SRC_INIT)) + 1
        End If
        get_onecapture = capl
    End If
End Function

' lstrlib.c:725  static void push_onecapture (MatchState *ms, int i,
'                                               const char *s, const char *e)
Private Sub push_onecapture(ByVal ms As Long, ByVal i As Long, ByVal s As Long, _
                            ByVal e As Long)
    Dim cap As Long
    Dim l As Long
    l = get_onecapture(ms, i, s, e, cap)
    If l <> CAP_POSITION Then
        lua_pushlstring MemGetLong(ms + MS_L), cap, l
    End If
End Sub

' lstrlib.c:735  static int push_captures (MatchState *ms, const char *s,
'                                            const char *e)
Private Function push_captures(ByVal ms As Long, ByVal s As Long, ByVal e As Long) As Long
    Dim i As Long
    Dim nlevels As Long
    If MemGetLong(ms + MS_LEVEL) = 0 And s <> 0 Then
        nlevels = 1
    Else
        nlevels = MemGetLong(ms + MS_LEVEL)
    End If
    luaL_checkstack MemGetLong(ms + MS_L), nlevels, AllocCStringA("too many captures")
    For i = 0 To nlevels - 1
        push_onecapture ms, i, s, e
    Next i
    push_captures = nlevels
End Function

' lstrlib.c:746  static int nospecials (const char *p, size_t l)
Private Function nospecials(ByVal p As Long, ByVal l As Long) As Boolean
    Dim upto As Long
    Dim seg As Long
    Dim i As Long
    Dim c As Long
    Dim found As Boolean
    upto = 0
    Do
        seg = p + upto
        found = False
        i = 0
        Do
            c = MemGetByte(seg + i)
            If c = 0 Then Exit Do
            If InStr(1, SPECIALS, Chr$(c), vbBinaryCompare) > 0 Then
                found = True
                Exit Do
            End If
            i = i + 1
        Loop
        If found Then
            nospecials = False
            Exit Function
        End If
        upto = upto + crt_strlen(seg) + 1
    Loop While upto <= l
    nospecials = True
End Function

' lstrlib.c:757  static void prepstate (MatchState *ms, lua_State *L,
'                        const char *s, size_t ls, const char *p, size_t lp)
Private Sub prepstate(ByVal ms As Long, ByVal L As Long, ByVal s As Long, _
                      ByVal ls As Long, ByVal p As Long, ByVal lp As Long)
    MemPutLong ms + MS_L, L
    MemPutLong ms + MS_MATCHDEPTH, MAXCCALLS
    MemPutLong ms + MS_SRC_INIT, s
    MemPutLong ms + MS_SRC_END, s + ls
    MemPutLong ms + MS_P_END, p + lp
End Sub

' lstrlib.c:767  static void reprepstate (MatchState *ms)
Private Sub reprepstate(ByVal ms As Long)
    MemPutLong ms + MS_LEVEL, 0
End Sub

' lstrlib.c:773  static int str_find_aux (lua_State *L, int find)
Private Function str_find_aux(ByVal L As Long, ByVal find As Long) As Long
    Dim ls As Long
    Dim lp As Long
    Dim s As Long
    Dim p As Long
    Dim initPos As Long
    Dim s2 As Long
    Dim s1 As Long
    Dim anchor As Boolean
    Dim ms As Long
    Dim res As Long

    ls = 0: lp = 0
    s = luaL_checklstring(L, 1, VarPtr(ls))
    p = luaL_checklstring(L, 2, VarPtr(lp))
    initPos = posrelatI(luaL_optinteger(L, 3, 1), ls) - 1
    If initPos > ls Then
        lua_pushnil L
        str_find_aux = 1
        Exit Function
    End If

    If find <> 0 And (lua_toboolean(L, 4) <> 0 Or nospecials(p, lp)) Then
        s2 = lmemfind(s + initPos, ls - initPos, p, lp)
        If s2 <> 0 Then
            lua_pushinteger L, (s2 - s) + 1
            lua_pushinteger L, (s2 - s) + lp
            str_find_aux = 2
            Exit Function
        End If
    Else
        s1 = s + initPos
        anchor = (MemGetByte(p) = Asc("^"))
        If anchor Then
            p = p + 1
            lp = lp - 1
        End If
        ms = MemAllocZero(MS_SIZE)
        prepstate ms, L, s, ls, p, lp
        Do
            reprepstate ms
            res = do_match(ms, s1, p)
            If res <> 0 Then
                If find <> 0 Then
                    lua_pushinteger L, (s1 - s) + 1
                    lua_pushinteger L, res - s
                    str_find_aux = push_captures(ms, 0, 0) + 2
                Else
                    str_find_aux = push_captures(ms, s1, res)
                End If
                MemFree ms
                Exit Function
            End If
            If anchor Then Exit Do
            If s1 >= MemGetLong(ms + MS_SRC_END) Then Exit Do
            s1 = s1 + 1
        Loop
        MemFree ms
    End If
    lua_pushnil L
    str_find_aux = 1
End Function

' lstrlib.c:819  static int str_find (lua_State *L)
Private Function str_find(ByVal L As Long) As Long
    str_find = str_find_aux(L, 1)
End Function

' lstrlib.c:824  static int str_match (lua_State *L)
Private Function str_match(ByVal L As Long) As Long
    str_match = str_find_aux(L, 0)
End Function

' lstrlib.c:838  static int gmatch_aux (lua_State *L)
Private Function gmatch_aux(ByVal L As Long) As Long
    Dim gm As Long
    Dim src As Long
    Dim e As Long
    gm = lua_touserdata(L, lua_upvalueindex(3))
    MemPutLong gm + GM_MS + MS_L, L
    src = MemGetLong(gm + GM_SRC)
    Do While src <= MemGetLong(gm + GM_MS + MS_SRC_END)
        reprepstate gm + GM_MS
        e = do_match(gm + GM_MS, src, MemGetLong(gm + GM_P))
        If e <> 0 And e <> MemGetLong(gm + GM_LAST) Then
            MemPutLong gm + GM_SRC, e
            MemPutLong gm + GM_LAST, e
            gmatch_aux = push_captures(gm + GM_MS, src, e)
            Exit Function
        End If
        src = src + 1
    Loop
    gmatch_aux = 0
End Function

' lstrlib.c:854  static int gmatch (lua_State *L)
Private Function gmatch(ByVal L As Long) As Long
    Dim ls As Long
    Dim lp As Long
    Dim s As Long
    Dim p As Long
    Dim initPos As Long
    Dim gm As Long
    ls = 0: lp = 0
    s = luaL_checklstring(L, 1, VarPtr(ls))
    p = luaL_checklstring(L, 2, VarPtr(lp))
    initPos = posrelatI(luaL_optinteger(L, 3, 1), ls) - 1
    lua_settop L, 2
    gm = lua_newuserdatauv(L, GM_SIZE, 0)
    If initPos > ls Then initPos = ls + 1
    prepstate gm + GM_MS, L, s, ls, p, lp
    MemPutLong gm + GM_SRC, s + initPos
    MemPutLong gm + GM_P, p
    MemPutLong gm + GM_LAST, 0
    lua_pushcclosure L, FnPtr(AddressOf gmatch_aux), 3
    gmatch = 1
End Function

' lstrlib.c:871  static void add_s (MatchState *ms, luaL_Buffer *b,
'                                    const char *s, const char *e)
Private Sub add_s(ByVal ms As Long, ByVal b As Long, ByVal s As Long, ByVal e As Long)
    Dim L As Long
    Dim remLen As Long
    Dim news As Long
    Dim p As Long
    Dim cap As Long
    Dim resl As Long
    Dim base As Long
    L = MemGetLong(ms + MS_L)
    remLen = 0
    news = lua_tolstring(L, 3, VarPtr(remLen))
    Do
        p = crt_memchr(news, L_ESC, remLen)
        If p = 0 Then Exit Do
        luaL_addlstring b, news, p - news
        p = p + 1
        If MemGetByte(p) = L_ESC Then
            luaL_addchar b, L_ESC
        ElseIf MemGetByte(p) = Asc("0") Then
            luaL_addlstring b, s, e - s
        ElseIf isDigitCh(MemGetByte(p)) Then
            resl = get_onecapture(ms, MemGetByte(p) - Asc("1"), s, e, cap)
            If resl = CAP_POSITION Then
                luaL_addvalue b
            Else
                luaL_addlstring b, cap, resl
            End If
        Else
            luaL_error1 L, "invalid use of '%c' in replacement string", L_ESC
        End If
        base = p + 1
        remLen = remLen - (base - news)
        news = base
    Loop
    luaL_addlstring b, news, remLen
End Sub

' lstrlib.c:906  static int add_value (MatchState *ms, luaL_Buffer *b,
'                           const char *s, const char *e, int tr)
Private Function add_value(ByVal ms As Long, ByVal b As Long, ByVal s As Long, _
                           ByVal e As Long, ByVal tr As Long) As Long
    Dim L As Long
    Dim n As Long
    L = MemGetLong(ms + MS_L)
    Select Case tr
        Case LUA_TFUNCTION
            lua_pushvalue L, 3
            n = push_captures(ms, s, e)
            lua_call L, n, 1
        Case LUA_TTABLE
            push_onecapture ms, 0, s, e
            lua_gettable L, 3
        Case Else
            add_s ms, b, s, e
            add_value = 1
            Exit Function
    End Select
    If lua_toboolean(L, -1) = 0 Then
        lua_pop L, 1
        luaL_addlstring b, s, e - s
        add_value = 0
    ElseIf lua_isstring(L, -1) = 0 Then
        add_value = luaL_error1(L, "invalid replacement value (a %s)", _
                    luaL_typename(L, -1))
    Else
        luaL_addvalue b
        add_value = 1
    End If
End Function

' lstrlib.c:942  static int str_gsub (lua_State *L)
Private Function str_gsub(ByVal L As Long) As Long
    Dim srcl As Long
    Dim lp As Long
    Dim src As Long
    Dim p As Long
    Dim lastmatch As Long
    Dim tr As Long
    Dim maxS As Long
    Dim anchor As Boolean
    Dim n As Long
    Dim changed As Long
    Dim ms As Long
    Dim b As Long
    Dim e As Long

    srcl = 0: lp = 0
    src = luaL_checklstring(L, 1, VarPtr(srcl))
    p = luaL_checklstring(L, 2, VarPtr(lp))
    lastmatch = 0
    tr = lua_type(L, 3)
    maxS = luaL_optinteger(L, 4, srcl + 1)
    anchor = (MemGetByte(p) = Asc("^"))
    n = 0
    changed = 0

    luaL_argexpected L, (tr = LUA_TNUMBER Or tr = LUA_TSTRING Or _
                         tr = LUA_TFUNCTION Or tr = LUA_TTABLE), 3, _
                     AllocCStringA("string/function/table")
    b = NewBuffer()
    luaL_buffinit L, b
    If anchor Then
        p = p + 1
        lp = lp - 1
    End If
    ms = MemAllocZero(MS_SIZE)
    prepstate ms, L, src, srcl, p, lp
    Do While n < maxS
        reprepstate ms
        e = do_match(ms, src, p)
        If e <> 0 And e <> lastmatch Then
            n = n + 1
            If add_value(ms, b, src, e, tr) <> 0 Then changed = 1
            src = e
            lastmatch = e
        ElseIf src < MemGetLong(ms + MS_SRC_END) Then
            luaL_addchar b, MemGetByte(src)
            src = src + 1
        Else
            Exit Do
        End If
        If anchor Then Exit Do
    Loop
    If changed = 0 Then
        lua_pushvalue L, 1
    Else
        luaL_addlstring b, src, MemGetLong(ms + MS_SRC_END) - src
        luaL_pushresult b
    End If
    MemFree ms
    FreeBuffer b
    lua_pushinteger L, n
    str_gsub = 2
End Function

'--- number formatting ----------------------------------------------------------

' lstrlib.c:1016  static lua_Number adddigit (char *buff, int n, lua_Number x)
Private Function adddigit(ByVal buff As Long, ByVal n As Long, ByVal x As Double) As Double
    Dim dd As Double
    Dim d As Long
    dd = l_floor(x)
    d = CLng(dd)
    If d < 10 Then
        MemPutByte buff + n, d + Asc("0")
    Else
        MemPutByte buff + n, d - 10 + Asc("a")
    End If
    adddigit = x - dd
End Function

' lstrlib.c:1024  static int num2straux (char *buff, int sz, lua_Number x)
Private Function num2straux(ByVal buff As Long, ByVal sz As Long, ByVal x As Double) As Long
    Dim e As Long
    Dim m As Double
    Dim n As Long
    Dim sp As Long

    If IsNaNValue(x) Or IsInfValue(x) Then
        num2straux = SprintfR8(buff, "%.14g", x)
        Exit Function
    ElseIf x = 0# Then
        n = SprintfR8(buff, "%.14g", x)
        sp = AllocCStringA("x0p+0")
        crt_memcpy buff + n, sp, 5
        MemFree sp
        num2straux = n + 5
        Exit Function
    End If

    e = 0
    m = l_frexp(x, e)
    n = 0
    If m < 0# Then
        MemPutByte buff + n, Asc("-")
        n = n + 1
        m = -m
    End If
    MemPutByte buff + n, Asc("0")
    n = n + 1
    MemPutByte buff + n, Asc("x")
    n = n + 1
    m = adddigit(buff, n, m * 2#)
    n = n + 1
    e = e - 1
    If m > 0# Then
        MemPutByte buff + n, Asc(".")
        n = n + 1
        Do
            m = adddigit(buff, n, m * 16#)
            n = n + 1
        Loop While m > 0#
    End If
    n = n + SprintfI4(buff + n, "p%+d", e)
    num2straux = n
End Function

' lstrlib.c:1056  static int lua_number2strx (lua_State *L, char *buff, int sz,
'                                              const char *fmt, lua_Number x)
Private Function lua_number2strx(ByVal L As Long, ByVal buff As Long, ByVal sz As Long, _
                                 ByVal fmtP As Long, ByVal x As Double) As Long
    Dim n As Long
    Dim i As Long
    Dim c As Long
    n = num2straux(buff, sz, x)
    c = MemGetByte(fmtP + 1)
    If c = Asc("A") Then
        For i = 0 To n - 1
            MemPutByte buff + i, toUpperCh(MemGetByte(buff + i))
        Next i
    ElseIf c <> Asc("a") Then
        lua_number2strx = luaL_error(L, "modifiers for format '%a'/'%A' not implemented")
        Exit Function
    End If
    lua_number2strx = n
End Function

' lstrlib.c:1122  static void addquoted (luaL_Buffer *b, const char *s, size_t len)
Private Sub addquoted(ByVal b As Long, ByVal s As Long, ByVal lenVal As Long)
    Dim i As Long
    Dim c As Long
    Dim num As String
    Dim k As Long
    luaL_addchar b, Asc("""")
    i = 0
    Do While i < lenVal
        c = MemGetByte(s + i)
        If c = Asc("""") Or c = Asc("\") Or c = Asc(Chr$(10)) Then
            luaL_addchar b, Asc("\")
            luaL_addchar b, c
        ElseIf isCtrl(c) Then
            luaL_addchar b, Asc("\")
            If Not isDigitCh(MemGetByte(s + i + 1)) Then
                num = CStr(c)
            Else
                num = Right$("000" & CStr(c), 3)
            End If
            For k = 1 To Len(num)
                luaL_addchar b, Asc(Mid$(num, k, 1))
            Next k
        Else
            luaL_addchar b, c
        End If
        i = i + 1
    Loop
    luaL_addchar b, Asc("""")
End Sub

' lstrlib.c:1151  static int quotefloat (lua_State *L, char *buff, lua_Number n)
Private Function quotefloat(ByVal L As Long, ByVal buff As Long, ByVal n As Double) As Long
    Dim s As String
    Dim sp As Long
    Dim nb As Long
    Dim fp As Long
    If IsInfValue(n) Then
        If n > 0# Then s = "1e9999" Else s = "-1e9999"
    ElseIf IsNaNValue(n) Then
        s = "(0/0)"
    Else
        fp = AllocCStringA("%a")
        nb = lua_number2strx(L, buff, MAX_ITEM, fp, n)
        MemFree fp
        quotefloat = nb
        Exit Function
    End If
    sp = AllocCStringA(s)
    crt_memcpy buff, sp, Len(s)
    quotefloat = Len(s)
    MemFree sp
End Function

' lstrlib.c:1175  static void addliteral (lua_State *L, luaL_Buffer *b, int arg)
Private Sub addliteral(ByVal L As Long, ByVal b As Long, ByVal arg As Long)
    Dim lenVal As Long
    Dim s As Long
    Dim buff As Long
    Dim nb As Long
    Dim n As Currency
    Dim fmt As String
    Select Case lua_type(L, arg)
        Case LUA_TSTRING
            lenVal = 0
            s = lua_tolstring(L, arg, VarPtr(lenVal))
            addquoted b, s, lenVal
        Case LUA_TNUMBER
            buff = luaL_prepbuffsize(b, MAX_ITEM)
            If lua_isinteger(L, arg) = 0 Then
                nb = quotefloat(L, buff, lua_tonumberx(L, arg, 0))
            Else
                n = lua_tointeger64(L, arg)
                If I64Eq(n, LUA_MININTEGER64()) Then
                    fmt = "0x%I64x"
                Else
                    fmt = "%I64d"
                End If
                nb = SprintfI8(buff, fmt, n)
            End If
            luaL_addsize b, nb
        Case LUA_TNIL, LUA_TBOOLEAN
            luaL_tolstring L, arg, 0
            luaL_addvalue b
        Case Else
            luaL_argerror L, arg, AllocCStringA("value has no literal form")
    End Select
End Sub

' lstrlib.c:1210  static const char *get2digits (const char *s)
Private Function get2digits(ByVal s As Long) As Long
    If isDigitCh(MemGetByte(s)) Then
        s = s + 1
        If isDigitCh(MemGetByte(s)) Then s = s + 1
    End If
    get2digits = s
End Function

' lstrlib.c:1225  static void checkformat (lua_State *L, const char *form,
'                                       const char *flags, int precision)
Private Sub checkformat(ByVal L As Long, ByVal form As Long, ByVal flags As Long, _
                        ByVal precision As Long)
    Dim spec As Long
    spec = form + 1
    spec = spec + crt_strspn(spec, flags)
    If MemGetByte(spec) <> Asc("0") Then
        spec = get2digits(spec)
        If MemGetByte(spec) = Asc(".") And precision <> 0 Then
            spec = spec + 1
            spec = get2digits(spec)
        End If
    End If
    If Not isAlpha(MemGetByte(spec)) Then
        luaL_error1 L, "invalid conversion specification: '%s'", form
    End If
End Sub

' lstrlib.c:1245  static const char *getformat (lua_State *L, const char *strfrmt,
'                                                char *form)
Private Function getformat(ByVal L As Long, ByVal strfrmt As Long, ByVal form As Long) As Long
    Dim lenVal As Long
    Dim p As Long
    p = AllocCStringA("-+#0 123456789.")
    lenVal = crt_strspn(strfrmt, p)
    MemFree p
    lenVal = lenVal + 1
    If lenVal >= MAX_FORMAT - 10 Then
        getformat = luaL_error(L, "invalid format (too long)")
        Exit Function
    End If
    MemPutByte form, L_ESC
    crt_memcpy form + 1, strfrmt, lenVal
    MemPutByte form + 1 + lenVal, 0
    getformat = strfrmt + lenVal - 1
End Function

' lstrlib.c:1263  static void addlenmod (char *form, const char *lenmod)
Private Sub addlenmod(ByVal form As Long, ByVal lenmod As Long)
    Dim l As Long
    Dim lm As Long
    Dim spec As Long
    If lenmod = 0 Then Exit Sub
    l = crt_strlen(form)
    lm = crt_strlen(lenmod)
    spec = MemGetByte(form + l - 1)
    crt_memcpy form + l - 1, lenmod, lm
    MemPutByte form + l + lm - 1, spec
    MemPutByte form + l + lm, 0
End Sub

' lstrlib.c:1273  static int str_format (lua_State *L)
Private Function str_format(ByVal L As Long) As Long
    Dim top As Long
    Dim arg As Long
    Dim sfl As Long
    Dim strfrmt As Long
    Dim strfrmtEnd As Long
    Dim flags As Long
    Dim b As Long
    Dim form As Long
    Dim buff As Long
    Dim nb As Long
    Dim maxitem As Long
    Dim conv As Long
    Dim n As Currency
    Dim lenVal As Long
    Dim s As Long
    Dim p As Long

    top = lua_gettop(L)
    arg = 1
    sfl = 0
    strfrmt = luaL_checklstring(L, arg, VarPtr(sfl))
    strfrmtEnd = strfrmt + sfl
    b = NewBuffer()
    luaL_buffinit L, b
    form = MemAllocZero(MAX_FORMAT)
    Do While strfrmt < strfrmtEnd
        If MemGetByte(strfrmt) <> L_ESC Then
            luaL_addchar b, MemGetByte(strfrmt)
            strfrmt = strfrmt + 1
        Else
            strfrmt = strfrmt + 1
            If MemGetByte(strfrmt) = L_ESC Then
                luaL_addchar b, L_ESC
                strfrmt = strfrmt + 1
            Else
                maxitem = MAX_ITEM
                buff = luaL_prepbuffsize(b, maxitem)
                nb = 0
                arg = arg + 1
                If arg > top Then
                    MemFree form
                    FreeBuffer b
                    str_format = luaL_argerror(L, arg, AllocCStringA("no value"))
                    Exit Function
                End If
                strfrmt = getformat(L, strfrmt, form)
                conv = MemGetByte(strfrmt)
                strfrmt = strfrmt + 1

                Select Case conv
                    Case Asc("c")
                        flags = AllocCStringA("-")
                        checkformat L, form, flags, 0
                        MemFree flags
                        nb = crt_sprintf_i4(buff, form, I64Lo(luaL_checkinteger64(L, arg)))
                    Case Asc("d"), Asc("i")
                        flags = AllocCStringA("-+0 ")
                        n = luaL_checkinteger64(L, arg)
                        checkformat L, form, flags, 1
                        MemFree flags
                        addlenmod form, Int64FmtLenPtr()
                        nb = crt_sprintf_i8(buff, form, n)
                    Case Asc("u")
                        flags = AllocCStringA("-0")
                        n = luaL_checkinteger64(L, arg)
                        checkformat L, form, flags, 1
                        MemFree flags
                        addlenmod form, Int64FmtLenPtr()
                        nb = crt_sprintf_i8(buff, form, n)
                    Case Asc("o"), Asc("x"), Asc("X")
                        flags = AllocCStringA("-#0")
                        n = luaL_checkinteger64(L, arg)
                        checkformat L, form, flags, 1
                        MemFree flags
                        addlenmod form, Int64FmtLenPtr()
                        nb = crt_sprintf_i8(buff, form, n)
                    Case Asc("a"), Asc("A")
                        flags = AllocCStringA("-+#0 ")
                        checkformat L, form, flags, 1
                        MemFree flags
                        addlenmod form, 0
                        nb = lua_number2strx(L, buff, maxitem, form, _
                                             luaL_checknumber(L, arg))
                    Case Asc("f"), Asc("e"), Asc("E"), Asc("g"), Asc("G")
                        If conv = Asc("f") Then
                            maxitem = MAX_ITEMF
                            buff = luaL_prepbuffsize(b, maxitem)
                        End If
                        flags = AllocCStringA("-+#0 ")
                        n = 0
                        Dim dbl As Double
                        dbl = luaL_checknumber(L, arg)
                        checkformat L, form, flags, 1
                        MemFree flags
                        addlenmod form, 0
                        nb = crt_sprintf_r8(buff, form, dbl)
                    Case Asc("p")
                        flags = AllocCStringA("-")
                        p = lua_topointer(L, arg)
                        checkformat L, form, flags, 0
                        MemFree flags
                        If p = 0 Then
                            p = AllocCStringA("(null)")
                            MemPutByte form + crt_strlen(form) - 1, Asc("s")
                        End If
                        nb = crt_sprintf_ptr(buff, form, p)
                        If MemGetByte(form + crt_strlen(form) - 1) = Asc("s") Then
                            MemFree p
                        End If
                    Case Asc("q")
                        If MemGetByte(form + 2) <> 0 Then
                            MemFree form
                            FreeBuffer b
                            str_format = luaL_error(L, "specifier '%q' cannot have modifiers")
                            Exit Function
                        End If
                        addliteral L, b, arg
                    Case Asc("s")
                        lenVal = 0
                        s = luaL_tolstring(L, arg, VarPtr(lenVal))
                        If MemGetByte(form + 2) = 0 Then
                            luaL_addvalue b
                        Else
                            luaL_argcheck L, (lenVal = crt_strlen(s)), arg, _
                                           AllocCStringA("string contains zeros")
                            flags = AllocCStringA("-")
                            checkformat L, form, flags, 1
                            MemFree flags
                            If crt_strchr(form, Asc(".")) = 0 And lenVal >= 100 Then
                                luaL_addvalue b
                            Else
                                nb = crt_sprintf_ptr(buff, form, s)
                                lua_pop L, 1
                            End If
                        End If
                    Case Else
                        MemFree form
                        FreeBuffer b
                        str_format = luaL_error1(L, "invalid conversion '%s' to 'format'", form)
                        Exit Function
                End Select
                luaL_addsize b, nb
            End If
        End If
    Loop
    MemFree form
    luaL_pushresult b
    FreeBuffer b
    str_format = 1
End Function

'--- pack / unpack --------------------------------------------------------------

' lstrlib.c:1447  static int getnum (const char **fmt, int df)
Private Function getnum(ByRef fmt As Long, ByVal df As Long) As Long
    Dim a As Long
    Dim c As Long
    If Not isDigitCh(MemGetByte(fmt)) Then
        getnum = df
        Exit Function
    End If
    a = 0
    Do
        c = MemGetByte(fmt)
        a = a * 10 + (c - Asc("0"))
        fmt = fmt + 1
    Loop While isDigitCh(MemGetByte(fmt)) And a <= (MAXSIZE - 9) \ 10
    getnum = a
End Function

' lstrlib.c:1466  static int getnumlimit (Header *h, const char **fmt, int df)
Private Function getnumlimit(ByVal h As Long, ByRef fmt As Long, ByVal df As Long) As Long
    Dim sz As Long
    sz = getnum(fmt, df)
    If sz > MAXINTSIZE Or sz <= 0 Then
        getnumlimit = luaL_error2(MemGetLong(h + HD_L), _
                    "integral size (%d) out of limits [1,%d]", CStr(sz), CStr(MAXINTSIZE))
        Exit Function
    End If
    getnumlimit = sz
End Function

' lstrlib.c:1478  static void initheader (lua_State *L, Header *h)
Private Sub initheader(ByVal L As Long, ByVal h As Long)
    MemPutLong h + HD_L, L
    MemPutLong h + HD_ISLITTLE, 1               ' native x86 endianness
    MemPutLong h + HD_MAXALIGN, 1
End Sub

' lstrlib.c:1488  static KOption getoption (Header *h, const char **fmt, int *size)
Private Function getoption(ByVal h As Long, ByRef fmt As Long, ByRef size As Long) As Long
    Dim opt As Long
    opt = MemGetByte(fmt)
    fmt = fmt + 1
    size = 0
    Select Case opt
        Case Asc("b"): size = 1: getoption = Kint
        Case Asc("B"): size = 1: getoption = Kuint
        Case Asc("h"): size = 2: getoption = Kint
        Case Asc("H"): size = 2: getoption = Kuint
        Case Asc("l"): size = 4: getoption = Kint
        Case Asc("L"): size = 4: getoption = Kuint
        Case Asc("j"): size = SZINT: getoption = Kint
        Case Asc("J"): size = SZINT: getoption = Kuint
        Case Asc("T"): size = 4: getoption = Kuint
        Case Asc("f"): size = 4: getoption = Kfloat
        Case Asc("n"): size = 8: getoption = Knumber
        Case Asc("d"): size = 8: getoption = Kdouble
        Case Asc("i"): size = getnumlimit(h, fmt, 4): getoption = Kint
        Case Asc("I"): size = getnumlimit(h, fmt, 4): getoption = Kuint
        Case Asc("s"): size = getnumlimit(h, fmt, 4): getoption = Kstring
        Case Asc("c")
            size = getnum(fmt, -1)
            If size = -1 Then
                getoption = luaL_error(MemGetLong(h + HD_L), _
                            "missing size for format option 'c'")
                Exit Function
            End If
            getoption = Kchar
        Case Asc("z"): getoption = Kzstr
        Case Asc("x"): size = 1: getoption = Kpadding
        Case Asc("X"): getoption = Kpaddalign
        Case Asc(" "): getoption = Knop
        Case Asc("<"): MemPutLong h + HD_ISLITTLE, 1: getoption = Knop
        Case Asc(">"): MemPutLong h + HD_ISLITTLE, 0: getoption = Knop
        Case Asc("="): MemPutLong h + HD_ISLITTLE, 1: getoption = Knop
        Case Asc("!")
            MemPutLong h + HD_MAXALIGN, getnumlimit(h, fmt, 8)
            getoption = Knop
        Case Else
            getoption = luaL_error1(MemGetLong(h + HD_L), _
                        "invalid format option '%c'", CStr(opt))
    End Select
End Function

' lstrlib.c:1541  static KOption getdetails (Header *h, size_t totalsize,
'                              const char **fmt, int *psize, int *ntoalign)
Private Function getdetails(ByVal h As Long, ByVal totalsize As Long, ByRef fmt As Long, _
                            ByRef psize As Long, ByRef ntoalign As Long) As Long
    Dim opt As Long
    Dim align As Long
    opt = getoption(h, fmt, psize)
    align = psize
    If opt = Kpaddalign Then
        If MemGetByte(fmt) = 0 Then
            luaL_argerror MemGetLong(h + HD_L), 1, _
                          AllocCStringA("invalid next option for option 'X'")
        Else
            opt = getoption(h, fmt, align)
            If opt = Kchar Or align = 0 Then
                luaL_argerror MemGetLong(h + HD_L), 1, _
                              AllocCStringA("invalid next option for option 'X'")
            End If
        End If
    End If
    If align <= 1 Or opt = Kchar Then
        ntoalign = 0
    Else
        If align > MemGetLong(h + HD_MAXALIGN) Then align = MemGetLong(h + HD_MAXALIGN)
        If (align And (align - 1)) <> 0 Then
            luaL_argerror MemGetLong(h + HD_L), 1, _
                          AllocCStringA("format asks for alignment not power of 2")
        End If
        ntoalign = (align - (totalsize And (align - 1))) And (align - 1)
    End If
    getdetails = opt
End Function

' lstrlib.c:1568  static void packint (luaL_Buffer *b, lua_Unsigned n,
'                                     int islittle, int size, int neg)
Private Sub packint(ByVal b As Long, ByVal n As Currency, ByVal islittle As Long, _
                    ByVal size As Long, ByVal neg As Long)
    Dim buff As Long
    Dim i As Long
    Dim idx As Long
    buff = luaL_prepbuffsize(b, size)
    For i = 0 To size - 1
        If islittle <> 0 Then idx = i Else idx = size - 1 - i
        MemPutByte buff + idx, I64Lo(n) And &HFF
        n = I64Shr(n, 8)
    Next i
    If neg <> 0 And size > SZINT Then
        For i = SZINT To size - 1
            If islittle <> 0 Then idx = i Else idx = size - 1 - i
            MemPutByte buff + idx, 255
        Next i
    End If
    luaL_addsize b, size
End Sub

' lstrlib.c:1589  static void copywithendian (char *dest, const char *src,
'                                            int size, int islittle)
Private Sub copywithendian(ByVal dest As Long, ByVal src As Long, ByVal size As Long, _
                           ByVal islittle As Long)
    Dim i As Long
    If islittle <> 0 Then
        crt_memcpy dest, src, size
    Else
        For i = 0 To size - 1
            MemPutByte dest + size - 1 - i, MemGetByte(src + i)
        Next i
    End If
End Sub

' lstrlib.c:1601  static int str_pack (lua_State *L)
Private Function str_pack(ByVal L As Long) As Long
    Dim b As Long
    Dim h As Long
    Dim fmt As Long
    Dim arg As Long
    Dim totalsize As Long
    Dim size As Long
    Dim ntoalign As Long
    Dim opt As Long
    Dim n As Currency
    Dim lim64 As Currency
    Dim lenVal As Long
    Dim s As Long
    Dim f As Single
    Dim d As Double

    fmt = luaL_checkstring(L, 1)
    arg = 1
    totalsize = 0
    h = MemAllocZero(HD_SIZE)
    initheader L, h
    lua_pushnil L
    b = NewBuffer()
    luaL_buffinit L, b
    Do While MemGetByte(fmt) <> 0
        opt = getdetails(h, totalsize, fmt, size, ntoalign)
        totalsize = totalsize + ntoalign + size
        Do While ntoalign > 0
            luaL_addchar b, 0
            ntoalign = ntoalign - 1
        Loop
        arg = arg + 1
        Select Case opt
            Case Kint
                n = luaL_checkinteger64(L, arg)
                If size < SZINT Then
                    lim64 = I64Shl(I64One(), size * 8 - 1)
                    luaL_argcheck L, (I64Cmp(n, I64Neg(lim64)) >= 0 And _
                                      I64Cmp(n, lim64) < 0), arg, _
                                   AllocCStringA("integer overflow")
                End If
                packint b, n, MemGetLong(h + HD_ISLITTLE), size, IIf(I64IsNeg(n), 1, 0)
            Case Kuint
                n = luaL_checkinteger64(L, arg)
                If size < SZINT Then
                    luaL_argcheck L, (I64UCmp(n, I64Shl(I64One(), size * 8)) < 0), arg, _
                                   AllocCStringA("unsigned overflow")
                End If
                packint b, n, MemGetLong(h + HD_ISLITTLE), size, 0
            Case Kfloat
                f = CSng(luaL_checknumber(L, arg))
                Dim pb As Long
                pb = luaL_prepbuffsize(b, 4)
                copywithendian pb, VarPtr(f), 4, MemGetLong(h + HD_ISLITTLE)
                luaL_addsize b, 4
            Case Knumber, Kdouble
                d = luaL_checknumber(L, arg)
                Dim pb2 As Long
                pb2 = luaL_prepbuffsize(b, 8)
                copywithendian pb2, VarPtr(d), 8, MemGetLong(h + HD_ISLITTLE)
                luaL_addsize b, 8
            Case Kchar
                lenVal = 0
                s = luaL_checklstring(L, arg, VarPtr(lenVal))
                luaL_argcheck L, (lenVal <= size), arg, _
                               AllocCStringA("string longer than given size")
                luaL_addlstring b, s, lenVal
                Do While lenVal < size
                    luaL_addchar b, 0
                    lenVal = lenVal + 1
                Loop
            Case Kstring
                lenVal = 0
                s = luaL_checklstring(L, arg, VarPtr(lenVal))
                If size < SZINT Then
                    luaL_argcheck L, (I64UCmp(I64FromLong(lenVal), _
                                       I64Shl(I64One(), size * 8)) < 0), arg, _
                                   AllocCStringA("string length does not fit in given size")
                End If
                packint b, I64FromLong(lenVal), MemGetLong(h + HD_ISLITTLE), size, 0
                luaL_addlstring b, s, lenVal
                totalsize = totalsize + lenVal
            Case Kzstr
                lenVal = 0
                s = luaL_checklstring(L, arg, VarPtr(lenVal))
                luaL_argcheck L, (crt_strlen(s) = lenVal), arg, _
                               AllocCStringA("string contains zeros")
                luaL_addlstring b, s, lenVal
                luaL_addchar b, 0
                totalsize = totalsize + lenVal + 1
            Case Kpadding
                luaL_addchar b, 0
                arg = arg - 1
            Case Kpaddalign, Knop
                arg = arg - 1
        End Select
    Loop
    luaL_pushresult b
    FreeBuffer b
    MemFree h
    str_pack = 1
End Function

' lstrlib.c:1700  static int str_packsize (lua_State *L)
Private Function str_packsize(ByVal L As Long) As Long
    Dim h As Long
    Dim fmt As Long
    Dim totalsize As Long
    Dim size As Long
    Dim ntoalign As Long
    Dim opt As Long
    fmt = luaL_checkstring(L, 1)
    totalsize = 0
    h = MemAllocZero(HD_SIZE)
    initheader L, h
    Do While MemGetByte(fmt) <> 0
        opt = getdetails(h, totalsize, fmt, size, ntoalign)
        luaL_argcheck L, (opt <> Kstring And opt <> Kzstr), 1, _
                       AllocCStringA("variable-length format")
        size = size + ntoalign
        luaL_argcheck L, (totalsize <= MAXSIZE - size), 1, _
                       AllocCStringA("format result too large")
        totalsize = totalsize + size
    Loop
    MemFree h
    lua_pushinteger L, totalsize
    str_packsize = 1
End Function

' lstrlib.c:1728  static lua_Integer unpackint (lua_State *L, const char *str,
'                                     int islittle, int size, int issigned)
Private Function unpackint(ByVal L As Long, ByVal strP As Long, ByVal islittle As Long, _
                           ByVal size As Long, ByVal issigned As Long) As Currency
    Dim res As Currency
    Dim i As Long
    Dim limit As Long
    Dim idx As Long
    Dim mask As Long
    Dim m As Currency
    res = I64Zero()
    If size <= SZINT Then limit = size Else limit = SZINT
    For i = limit - 1 To 0 Step -1
        If islittle <> 0 Then idx = i Else idx = size - 1 - i
        res = I64Or(I64Shl(res, 8), I64FromLong(MemGetByte(strP + idx)))
    Next i
    If size < SZINT Then
        If issigned <> 0 Then
            m = I64Shl(I64One(), size * 8 - 1)
            res = I64Sub(I64Xor(res, m), m)
        End If
    ElseIf size > SZINT Then
        If issigned = 0 Or Not I64IsNeg(res) Then mask = 0 Else mask = 255
        For i = SZINT To size - 1
            If islittle <> 0 Then idx = i Else idx = size - 1 - i
            If MemGetByte(strP + idx) <> mask Then
                unpackint = luaL_error1(L, _
                    "%d-byte integer does not fit into Lua Integer", CStr(size))
                Exit Function
            End If
        Next i
    End If
    unpackint = res
End Function

' lstrlib.c:1754  static int str_unpack (lua_State *L)
Private Function str_unpack(ByVal L As Long) As Long
    Dim h As Long
    Dim fmt As Long
    Dim ld As Long
    Dim data As Long
    Dim pos As Long
    Dim n As Long
    Dim size As Long
    Dim ntoalign As Long
    Dim opt As Long
    Dim res As Currency
    Dim len64 As Currency
    Dim lenVal As Long
    Dim f As Single
    Dim d As Double

    fmt = luaL_checkstring(L, 1)
    ld = 0
    data = luaL_checklstring(L, 2, VarPtr(ld))
    pos = posrelatI(luaL_optinteger(L, 3, 1), ld) - 1
    n = 0
    luaL_argcheck L, (pos <= ld), 3, AllocCStringA("initial position out of string")
    h = MemAllocZero(HD_SIZE)
    initheader L, h
    Do While MemGetByte(fmt) <> 0
        opt = getdetails(h, pos, fmt, size, ntoalign)
        luaL_argcheck L, ((ntoalign + size) <= (ld - pos)), 2, _
                       AllocCStringA("data string too short")
        pos = pos + ntoalign
        luaL_checkstack L, 2, AllocCStringA("too many results")
        n = n + 1
        Select Case opt
            Case Kint
                res = unpackint(L, data + pos, MemGetLong(h + HD_ISLITTLE), size, 1)
                lua_pushinteger64 L, res
            Case Kuint
                res = unpackint(L, data + pos, MemGetLong(h + HD_ISLITTLE), size, 0)
                lua_pushinteger64 L, res
            Case Kfloat
                copywithendian VarPtr(f), data + pos, 4, MemGetLong(h + HD_ISLITTLE)
                lua_pushnumber L, CDbl(f)
            Case Knumber, Kdouble
                copywithendian VarPtr(d), data + pos, 8, MemGetLong(h + HD_ISLITTLE)
                lua_pushnumber L, d
            Case Kchar
                lua_pushlstring L, data + pos, size
            Case Kstring
                len64 = unpackint(L, data + pos, MemGetLong(h + HD_ISLITTLE), size, 0)
                luaL_argcheck L, (I64UCmp(len64, I64FromLong(ld - pos - size)) <= 0), 2, _
                               AllocCStringA("data string too short")
                lenVal = I64Lo(len64)
                lua_pushlstring L, data + pos + size, lenVal
                pos = pos + lenVal
            Case Kzstr
                lenVal = crt_strlen(data + pos)
                luaL_argcheck L, (pos + lenVal < ld), 2, _
                               AllocCStringA("unfinished string for format 'z'")
                lua_pushlstring L, data + pos, lenVal
                pos = pos + lenVal + 1
            Case Kpaddalign, Kpadding, Knop
                n = n - 1
        End Select
        pos = pos + size
    Loop
    MemFree h
    lua_pushinteger L, pos + 1
    str_unpack = n + 1
End Function

'--- registration ---------------------------------------------------------------

' lstrlib.c:1852  static void createmetatable (lua_State *L)
Private Sub createmetatable(ByVal L As Long)
    Dim regs(0 To 19) As Long
    Dim i As Long

    regs(0) = AllocCStringA("__add"):  regs(1) = FnPtr(AddressOf arith_add)
    regs(2) = AllocCStringA("__sub"):  regs(3) = FnPtr(AddressOf arith_sub)
    regs(4) = AllocCStringA("__mul"):  regs(5) = FnPtr(AddressOf arith_mul)
    regs(6) = AllocCStringA("__mod"):  regs(7) = FnPtr(AddressOf arith_mod)
    regs(8) = AllocCStringA("__pow"):  regs(9) = FnPtr(AddressOf arith_pow)
    regs(10) = AllocCStringA("__div"): regs(11) = FnPtr(AddressOf arith_div)
    regs(12) = AllocCStringA("__idiv"): regs(13) = FnPtr(AddressOf arith_idiv)
    regs(14) = AllocCStringA("__unm"): regs(15) = FnPtr(AddressOf arith_unm)
    regs(16) = AllocCStringA("__index"): regs(17) = 0
    regs(18) = 0: regs(19) = 0

    lua_createtable L, 0, 9
    luaL_setfuncs L, VarPtr(regs(0)), 0
    For i = 0 To 17 Step 2
        If regs(i) <> 0 Then MemFree regs(i)
    Next i

    lua_pushstring L, AllocCStringA("")
    lua_pushvalue L, -2
    lua_setmetatable L, -2
    lua_pop L, 1
    lua_pushvalue L, -2
    lua_setfield L, -2, AllocCStringA("__index")
    lua_pop L, 1
End Sub

' lstrlib.c:1869  LUAMOD_API int luaopen_string (lua_State *L)
Public Function luaopen_string(ByVal L As Long) As Long
    Dim regs(0 To 37) As Long
    Dim i As Long

    regs(0) = AllocCStringA("byte"):     regs(1) = FnPtr(AddressOf str_byte)
    regs(2) = AllocCStringA("char"):     regs(3) = FnPtr(AddressOf str_char)
    regs(4) = AllocCStringA("dump"):     regs(5) = FnPtr(AddressOf str_dump)
    regs(6) = AllocCStringA("find"):     regs(7) = FnPtr(AddressOf str_find)
    regs(8) = AllocCStringA("format"):   regs(9) = FnPtr(AddressOf str_format)
    regs(10) = AllocCStringA("gmatch"):  regs(11) = FnPtr(AddressOf gmatch)
    regs(12) = AllocCStringA("gsub"):    regs(13) = FnPtr(AddressOf str_gsub)
    regs(14) = AllocCStringA("len"):     regs(15) = FnPtr(AddressOf str_len)
    regs(16) = AllocCStringA("lower"):   regs(17) = FnPtr(AddressOf str_lower)
    regs(18) = AllocCStringA("match"):   regs(19) = FnPtr(AddressOf str_match)
    regs(20) = AllocCStringA("rep"):     regs(21) = FnPtr(AddressOf str_rep)
    regs(22) = AllocCStringA("reverse"): regs(23) = FnPtr(AddressOf str_reverse)
    regs(24) = AllocCStringA("sub"):     regs(25) = FnPtr(AddressOf str_sub)
    regs(26) = AllocCStringA("upper"):   regs(27) = FnPtr(AddressOf str_upper)
    regs(28) = AllocCStringA("pack"):    regs(29) = FnPtr(AddressOf str_pack)
    regs(30) = AllocCStringA("packsize"): regs(31) = FnPtr(AddressOf str_packsize)
    regs(32) = AllocCStringA("unpack"):  regs(33) = FnPtr(AddressOf str_unpack)
    regs(34) = 0: regs(35) = 0: regs(36) = 0: regs(37) = 0

    lua_createtable L, 0, 17
    luaL_setfuncs L, VarPtr(regs(0)), 0
    For i = 0 To 33 Step 2
        If regs(i) <> 0 Then MemFree regs(i)
    Next i

    createmetatable L
    luaopen_string = 1
End Function
