Attribute VB_Name = "mUtf8Lib"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\lutf8lib.c (291 lines)
' Header : lualib.h
' Role   : UTF-8 library (len, codepoint, char, offset, codes)
' Status : COMPLETE (verified by TestUtf8Lib)
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'
' utfint is a 32-bit unsigned value stored in a Long. MAXUTF (0x7FFFFFFF)
' fits in a positive Long; comparisons with that limit are unsigned.
'
' Function checklist (source line, C name):
'   [x]    47  u_posrelat
'   [x]    61  utf8_decode
'   [x]    96  utflen
'   [x]   126  codepoint
'   [x]   155  pushutfchar
'   [x]   165  utfchar
'   [x]   187  byteoffset
'   [x]   228  iter_aux
'   [x]   249  iter_auxstrict
'   [x]   253  iter_auxlax
'   [x]   258  iter_codes
'   [x]   285  luaopen_utf8
'===============================================================================
Option Explicit

Private Const MAXUNICODE As Long = &H10FFFF
Private Const MAXUTF As Long = &H7FFFFFFF
Private Const MSGINVALID As String = "invalid UTF-8 code"

' #define iscont(c) (((c) & 0xC0) == 0x80)
Private Function iscont(ByVal c As Long) As Boolean
    iscont = ((c And &HC0) = &H80)
End Function

Private Function iscontp(ByVal p As Long) As Boolean
    iscontp = iscont(MemGetByte(p))
End Function

' lutf8lib.c:47  static lua_Integer u_posrelat (lua_Integer pos, size_t len)
Private Function u_posrelat(ByVal pos As Long, ByVal lenVal As Long) As Long
    If pos >= 0 Then
        u_posrelat = pos
    ElseIf U32Cmp(NegW32(pos), lenVal) > 0 Then
        u_posrelat = 0
    Else
        u_posrelat = lenVal + pos + 1
    End If
End Function

' lutf8lib.c:61  static const char *utf8_decode (const char *s, utfint *val,
'                                              int strict)
Private Function utf8_decode(ByVal s As Long, ByVal valPtr As Long, _
                             ByVal strict As Boolean) As Long
    Dim limits(0 To 5) As Long
    Dim c As Long
    Dim res As Long
    Dim count As Long
    Dim cc As Long

    limits(0) = &HFFFFFFFF
    limits(1) = &H80
    limits(2) = &H800
    limits(3) = &H10000
    limits(4) = &H200000
    limits(5) = &H4000000

    c = MemGetByte(s)
    res = 0
    If c < &H80 Then
        res = c
    Else
        count = 0
        Do While (c And &H40) <> 0
            count = count + 1
            cc = MemGetByte(s + count)
            If Not iscont(cc) Then
                utf8_decode = 0
                Exit Function
            End If
            res = U32Shl(res, 6) Or (cc And &H3F)
            c = U32Shl(c, 1)
        Loop
        res = res Or U32Shl(c And &H7F, count * 5)
        If count > 5 Then
            utf8_decode = 0
            Exit Function
        End If
        If U32Cmp(res, MAXUTF) > 0 Then
            utf8_decode = 0
            Exit Function
        End If
        If U32Less(res, limits(count)) Then
            utf8_decode = 0
            Exit Function
        End If
        s = s + count
    End If
    If strict Then
        If U32Cmp(res, MAXUNICODE) > 0 Then
            utf8_decode = 0
            Exit Function
        End If
        If res >= &HD800& And res <= &HDFFF& Then
            utf8_decode = 0
            Exit Function
        End If
    End If
    If valPtr <> 0 Then MemPutLong valPtr, res
    utf8_decode = s + 1
End Function

' lutf8lib.c:96  static int utflen (lua_State *L)
Private Function utflen(ByVal L As Long) As Long
    Dim n As Long
    Dim lenVal As Long
    Dim s As Long
    Dim posi As Long
    Dim posj As Long
    Dim lax As Long
    Dim s1 As Long

    lenVal = 0
    s = luaL_checklstring(L, 1, VarPtr(lenVal))
    posi = u_posrelat(luaL_optinteger(L, 2, 1), lenVal)
    posj = u_posrelat(luaL_optinteger(L, 3, -1), lenVal)
    lax = lua_toboolean(L, 4)
    luaL_argcheck L, (1 <= posi), 2, AllocCStringA("initial position out of bounds")
    posi = posi - 1
    luaL_argcheck L, (posi <= lenVal), 2, AllocCStringA("initial position out of bounds")
    posj = posj - 1
    luaL_argcheck L, (posj < lenVal), 3, AllocCStringA("final position out of bounds")
    Do While posi <= posj
        s1 = utf8_decode(s + posi, 0, (lax = 0))
        If s1 = 0 Then
            lua_pushnil L
            lua_pushinteger L, posi + 1
            utflen = 2
            Exit Function
        End If
        posi = s1 - s
        n = n + 1
    Loop
    lua_pushinteger L, n
    utflen = 1
End Function

' lutf8lib.c:126  static int codepoint (lua_State *L)
Private Function codepoint(ByVal L As Long) As Long
    Dim lenVal As Long
    Dim s As Long
    Dim posi As Long
    Dim pose As Long
    Dim lax As Long
    Dim n As Long
    Dim se As Long
    Dim code As Long

    lenVal = 0
    s = luaL_checklstring(L, 1, VarPtr(lenVal))
    posi = u_posrelat(luaL_optinteger(L, 2, 1), lenVal)
    pose = u_posrelat(luaL_optinteger(L, 3, posi), lenVal)
    lax = lua_toboolean(L, 4)
    luaL_argcheck L, (posi >= 1), 2, AllocCStringA("out of bounds")
    luaL_argcheck L, (pose <= lenVal), 3, AllocCStringA("out of bounds")
    If posi > pose Then
        codepoint = 0
        Exit Function
    End If
    If pose - posi >= 2147483647 Then
        codepoint = luaL_error(L, "string slice too long")
        Exit Function
    End If
    n = (pose - posi) + 1
    luaL_checkstack L, n, AllocCStringA("string slice too long")
    n = 0
    se = s + pose
    s = s + posi - 1
    Do While s < se
        s = utf8_decode(s, VarPtr(code), (lax = 0))
        If s = 0 Then
            codepoint = luaL_error(L, MSGINVALID)
            Exit Function
        End If
        lua_pushinteger L, code
        n = n + 1
    Loop
    codepoint = n
End Function

' lutf8lib.c:155  static void pushutfchar (lua_State *L, int arg)
Private Sub pushutfchar(ByVal L As Long, ByVal arg As Long)
    Dim code As Long
    Dim dummy As Long
    code = luaL_checkinteger(L, arg)
    luaL_argcheck L, U32LessEq(code, MAXUTF), arg, AllocCStringA("value out of range")
    dummy = luaO_pushfstring1(L, "%U", code)
End Sub

' lutf8lib.c:165  static int utfchar (lua_State *L)
Private Function utfchar(ByVal L As Long) As Long
    Dim n As Long
    Dim i As Long
    Dim b As Long
    n = lua_gettop(L)
    If n = 1 Then
        pushutfchar L, 1
    Else
        b = MemAllocZero(528)
        luaL_buffinit L, b
        For i = 1 To n
            pushutfchar L, i
            luaL_addvalue b
        Next i
        luaL_pushresult b
        MemFree b
    End If
    utfchar = 1
End Function

' lutf8lib.c:187  static int byteoffset (lua_State *L)
Private Function byteoffset(ByVal L As Long) As Long
    Dim lenVal As Long
    Dim s As Long
    Dim n As Long
    Dim posi As Long

    lenVal = 0
    s = luaL_checklstring(L, 1, VarPtr(lenVal))
    n = luaL_checkinteger(L, 2)
    If n >= 0 Then
        posi = 1
    Else
        posi = lenVal + 1
    End If
    posi = u_posrelat(luaL_optinteger(L, 3, posi), lenVal)
    luaL_argcheck L, (1 <= posi), 3, AllocCStringA("position out of bounds")
    posi = posi - 1
    luaL_argcheck L, (posi <= lenVal), 3, AllocCStringA("position out of bounds")
    If n = 0 Then
        Do While posi > 0 And iscontp(s + posi)
            posi = posi - 1
        Loop
    Else
        If iscontp(s + posi) Then
            byteoffset = luaL_error(L, "initial position is a continuation byte")
            Exit Function
        End If
        If n < 0 Then
            Do While n < 0 And posi > 0
                Do
                    posi = posi - 1
                Loop While posi > 0 And iscontp(s + posi)
                n = n + 1
            Loop
        Else
            n = n - 1
            Do While n > 0 And posi < lenVal
                Do
                    posi = posi + 1
                Loop While iscontp(s + posi)
                n = n - 1
            Loop
        End If
    End If
    If n = 0 Then
        lua_pushinteger L, posi + 1
    Else
        lua_pushnil L
    End If
    byteoffset = 1
End Function

' lutf8lib.c:228  static int iter_aux (lua_State *L, int strict)
Private Function iter_aux(ByVal L As Long, ByVal strict As Boolean) As Long
    Dim lenVal As Long
    Dim s As Long
    Dim n As Long
    Dim code As Long
    Dim nextP As Long

    lenVal = 0
    s = luaL_checklstring(L, 1, VarPtr(lenVal))
    n = lua_tointeger(L, 2)
    If U32Less(n, lenVal) Then
        Do While iscontp(s + n)
            n = n + 1
        Loop
    End If
    If U32Cmp(n, lenVal) >= 0 Then
        iter_aux = 0
        Exit Function
    End If
    nextP = utf8_decode(s + n, VarPtr(code), strict)
    If nextP = 0 Then
        iter_aux = luaL_error(L, MSGINVALID)
        Exit Function
    End If
    If iscontp(nextP) Then
        iter_aux = luaL_error(L, MSGINVALID)
        Exit Function
    End If
    lua_pushinteger L, AddW32(n, 1)
    lua_pushinteger L, code
    iter_aux = 2
End Function

' lutf8lib.c:249  static int iter_auxstrict (lua_State *L)
Private Function iter_auxstrict(ByVal L As Long) As Long
    iter_auxstrict = iter_aux(L, True)
End Function

' lutf8lib.c:253  static int iter_auxlax (lua_State *L)
Private Function iter_auxlax(ByVal L As Long) As Long
    iter_auxlax = iter_aux(L, False)
End Function

' lutf8lib.c:258  static int iter_codes (lua_State *L)
Private Function iter_codes(ByVal L As Long) As Long
    Dim lax As Long
    Dim s As Long
    lax = lua_toboolean(L, 2)
    s = luaL_checkstring(L, 1)
    luaL_argcheck L, Not iscontp(s), 1, AllocCStringA(MSGINVALID)
    If lax <> 0 Then
        lua_pushcfunction L, FnPtr(AddressOf iter_auxlax)
    Else
        lua_pushcfunction L, FnPtr(AddressOf iter_auxstrict)
    End If
    lua_pushvalue L, 1
    lua_pushinteger L, 0
    iter_codes = 3
End Function

' lutf8lib.c:285  LUAMOD_API int luaopen_utf8 (lua_State *L)
Public Function luaopen_utf8(ByVal L As Long) As Long
    Dim regs(0 To 13) As Long
    Dim i As Long
    Dim patt As Long

    regs(0) = AllocCStringA("offset"):    regs(1) = FnPtr(AddressOf byteoffset)
    regs(2) = AllocCStringA("codepoint"): regs(3) = FnPtr(AddressOf codepoint)
    regs(4) = AllocCStringA("char"):      regs(5) = FnPtr(AddressOf utfchar)
    regs(6) = AllocCStringA("len"):       regs(7) = FnPtr(AddressOf utflen)
    regs(8) = AllocCStringA("codes"):     regs(9) = FnPtr(AddressOf iter_codes)
    regs(10) = AllocCStringA("charpattern"): regs(11) = 0
    regs(12) = 0: regs(13) = 0

    lua_createtable L, 0, 6
    luaL_setfuncs L, VarPtr(regs(0)), 0
    For i = 0 To 11 Step 2
        If regs(i) <> 0 Then MemFree regs(i)
    Next i

    ' UTF8PATT = "[\0-\x7F\xC2-\xFD][\x80-\xBF]*" (14 bytes)
    patt = MemAllocZero(14)
    MemPutByte patt + 0, &H5B
    MemPutByte patt + 1, &H0
    MemPutByte patt + 2, &H2D
    MemPutByte patt + 3, &H7F
    MemPutByte patt + 4, &HC2
    MemPutByte patt + 5, &H2D
    MemPutByte patt + 6, &HFD
    MemPutByte patt + 7, &H5D
    MemPutByte patt + 8, &H5B
    MemPutByte patt + 9, &H80
    MemPutByte patt + 10, &H2D
    MemPutByte patt + 11, &HBF
    MemPutByte patt + 12, &H5D
    MemPutByte patt + 13, &H2A
    lua_pushlstring L, patt, 14
    lua_setfield L, -2, AllocCStringA("charpattern")
    MemFree patt

    luaopen_utf8 = 1
End Function
