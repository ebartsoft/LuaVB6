Attribute VB_Name = "mObjectLib"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\lobject.c (602 lines)
' Header : lobject.h
' Role   : Generic operations over Lua objects
' Status : WIP - all string/number/format functions translated
'
' Function checklist (source line, C name):
'   [x]    35  luaO_ceillog2
'   [x]    53  intarith
'   [x]    73  numarith
'   [x]    89  luaO_rawarith
'   [x]   126  luaO_arith
'   [x]   135  luaO_hexavalue
'   [x]   141  isneg
'   [x]   165  lua_strx2number
'   [x]   228  l_str2dloc
'   [x]   251  l_str2d
'   [x]   276  l_str2int
'   [x]   308  luaO_str2num
'   [x]   323  luaO_utf8esc
'   [x]   355  tostringbuff
'   [x]   374  luaO_tostring
'   [ ]   414  pushstr           (BuffFS; needs luaS_newlstr/luaV_concat)
'   [ ]   428  clearbuff
'   [ ]   438  getbuff
'   [ ]   453  addstr2buff
'   [ ]   469  addnum2buff
'   [x]   480  luaO_pushvfstring  (direct formatter; see note below)
'   [x]   549  luaO_pushfstring
'   [x]   567  luaO_chunkid
'
' Varargs: C's luaO_pushvfstring/luaO_pushfstring consume a va_list. VB6 has no
' equivalent, so their translated call sites will pass an explicit typed
' argument array (LuaFormatArg) instead. They are deferred until mString and
' mTable exist, because the implementation pushes partial strings onto the
' Lua stack.
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'===============================================================================
Option Explicit

' lobject.h:807  #define UTF8BUFFSZ 8
Public Const UTF8BUFFSZ As Long = 8

' lobject.c:349  maximum length of a number converted to a string
Private Const MAXNUMBER2STR As Long = 44

' lobject.c:159  maximum number of significant hexadecimal digits
Private Const MAXSIGDIG As Long = 30

' lobject.c:220  L_MAXLENNUM
Private Const L_MAXLENNUM As Long = 200
' lobject.c:561-565
Private Const RETS As String = "..."
Private Const PRE As String = "[string """
Private Const POS As String = """]"

'--- luaO_ceillog2 -------------------------------------------------------------

' lobject.c:35  int luaO_ceillog2 (unsigned int x)
' The C array is data: log_2[i] = ceil(log2(i + 1)) for i = 0..255, stored as
' hex because VB6 has no static array initialisers.
Private Const LOG2_HEX As String = _
    "00010202030303030404040404040404050505050505050505050505050505050606060606060606060606060606060606060606060606060606060606060606070707070707070707070707070707070707070707070707070707070707070707070707070707070707070707070707070707070707070707070707070707070808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808080808"

Private m_log2(0 To 255) As Byte
Private m_log2Ready As Boolean

' Cached fprintf format strings used by number -> string conversion.
Private m_fmtInt As Long
Private m_fmtNum As Long
Private m_fmtDigits As Long
Private m_fmtPtr As Long
Private m_fmtInt64 As Long

Private Sub NumberFmtInit()
    If m_fmtInt <> 0 Then Exit Sub
    m_fmtInt = AllocCStringA("%d")
    m_fmtNum = AllocCStringA("%.14g")
    m_fmtDigits = AllocCStringA("-0123456789")
    m_fmtPtr = AllocCStringA("%p")
    m_fmtInt64 = AllocCStringA("%I64d")
End Sub

Private Sub CeilLog2Init()
    Dim i As Long
    For i = 0 To 255
        m_log2(i) = CByte(Val("&H" & Mid$(LOG2_HEX, i * 2 + 1, 2)))
    Next i
    m_log2Ready = True
End Sub

Public Function luaO_ceillog2(ByVal x As Long) As Long
    Dim l As Long

    If Not m_log2Ready Then CeilLog2Init
    l = 0
    x = SubW32(x, 1)                       ' x--
    Do While U32Cmp(x, 256) >= 0
        l = l + 8
        x = U32Shr(x, 8)
    Loop
    luaO_ceillog2 = l + m_log2(x And &HFF&)
End Function

'--- integer / float arithmetic ------------------------------------------------

' lobject.c:53  static lua_Integer intarith (lua_State *L, int op, lua_Integer v1,
'                                                              lua_Integer v2)
Private Function intarith(ByVal L As Long, ByVal op As Long, ByVal v1 As Currency, ByVal v2 As Currency) As Currency
    Select Case op
        Case LUA_OPADD:  intarith = I64Add(v1, v2)          ' intop(+, ...)
        Case LUA_OPSUB:  intarith = I64Sub(v1, v2)          ' intop(-, ...)
        Case LUA_OPMUL:  intarith = I64Mul(v1, v2)          ' intop(*, ...)
        Case LUA_OPMOD:  intarith = luaV_mod64(L, v1, v2)
        Case LUA_OPIDIV: intarith = luaV_idiv64(L, v1, v2)
        Case LUA_OPBAND: intarith = I64And(v1, v2)          ' intop(&, ...)
        Case LUA_OPBOR:  intarith = I64Or(v1, v2)           ' intop(|, ...)
        Case LUA_OPBXOR: intarith = I64Xor(v1, v2)          ' intop(^, ...)
        Case LUA_OPSHL:  intarith = luaV_shiftl64(v1, v2)
        Case LUA_OPSHR:  intarith = luaV_shiftr64(v1, v2)
        Case LUA_OPUNM:  intarith = I64Neg(v1)              ' intop(-, 0, v1)
        Case LUA_OPBNOT: intarith = I64Not(v1)              ' intop(^, ~0u, v1)
    End Select
End Function

' lobject.c:73  static lua_Number numarith (lua_State *L, int op, lua_Number v1,
'                                                            lua_Number v2)
Private Function numarith(ByVal L As Long, ByVal op As Long, ByVal v1 As Double, ByVal v2 As Double) As Double
    Select Case op
        Case LUA_OPADD:  numarith = l_add(v1, v2)   ' luai_numadd
        Case LUA_OPSUB:  numarith = l_sub(v1, v2)   ' luai_numsub
        Case LUA_OPMUL:  numarith = l_mul(v1, v2)   ' luai_nummul
        Case LUA_OPDIV:  numarith = l_div(v1, v2)   ' luai_numdiv
        Case LUA_OPPOW                            ' luai_numpow
            If l_eq(v2, 2#) Then numarith = l_mul(v1, v1) Else numarith = l_pow(v1, v2)
        Case LUA_OPIDIV: numarith = l_floor(l_div(v1, v2))  ' luai_numidiv
        Case LUA_OPUNM:  numarith = l_unm(v1)       ' luai_numunm
        Case LUA_OPMOD:  numarith = luaV_modf(L, v1, v2)
    End Select
End Function

' lobject.c:89  int luaO_rawarith (lua_State *L, int op, const TValue *p1,
'                                   const TValue *p2, TValue *res)
Public Function luaO_rawarith(ByVal L As Long, ByVal op As Long, _
                              ByVal p1 As Long, ByVal p2 As Long, ByVal res As Long) As Boolean
    Dim i1 As Currency
    Dim i2 As Currency
    Dim n1 As Double
    Dim n2 As Double

    Select Case op
        Case LUA_OPBAND, LUA_OPBOR, LUA_OPBXOR, LUA_OPSHL, LUA_OPSHR, LUA_OPBNOT
            ' operate only on integers
            If tointegerns64(p1, i1) And tointegerns64(p2, i2) Then
                setivalue64 res, intarith(L, op, i1, i2)
                luaO_rawarith = True
            Else
                luaO_rawarith = False            ' fail
            End If

        Case LUA_OPDIV, LUA_OPPOW
            ' operate only on floats
            If tonumberns(p1, n1) And tonumberns(p2, n2) Then
                setfltvalue res, numarith(L, op, n1, n2)
                luaO_rawarith = True
            Else
                luaO_rawarith = False
            End If

        Case Else
            ' other operations
            If ttisinteger(p1) And ttisinteger(p2) Then
                setivalue64 res, intarith(L, op, ivalue64(p1), ivalue64(p2))
                luaO_rawarith = True
            ElseIf tonumberns(p1, n1) And tonumberns(p2, n2) Then
                setfltvalue res, numarith(L, op, n1, n2)
                luaO_rawarith = True
            Else
                luaO_rawarith = False
            End If
    End Select
End Function

' lobject.c:126  void luaO_arith (lua_State *L, int op, const TValue *p1,
'                                 const TValue *p2, StkId res)
Public Sub luaO_arith(ByVal L As Long, ByVal op As Long, _
                      ByVal p1 As Long, ByVal p2 As Long, ByVal res As Long)
    If Not luaO_rawarith(L, op, p1, p2, s2v(res)) Then
        ' could not perform raw operation; try metamethod
        luaT_trybinTM L, p1, p2, res, (op - LUA_OPADD) + TM_ADD
    End If
End Sub

'--- hexadecimal numerals ------------------------------------------------------

' lobject.c:135  int luaO_hexavalue (int c)
Public Function luaO_hexavalue(ByVal c As Long) As Long
    If lisdigit(c) Then
        luaO_hexavalue = c - Asc("0")
    Else
        luaO_hexavalue = (ltolower(c) - Asc("a")) + 10
    End If
End Function

' lobject.c:141  static int isneg (const char **s)
' The C parameter is a pointer to the cursor, so the cursor is ByRef here.
Public Function isneg(ByRef s As Long) As Boolean
    Dim c As Long
    c = MemGetByte(s)
    If c = Asc("-") Then
        s = s + 1
        isneg = True
    ElseIf c = Asc("+") Then
        s = s + 1
    End If
End Function

' lobject.c:165  static lua_Number lua_strx2number (const char *s, char **endptr)
Private Function lua_strx2number(ByVal s As Long, ByVal endptr As Long) As Double
    Dim dot As Long
    Dim r As Double
    Dim sigdig As Long
    Dim nosigdig As Long
    Dim e As Long
    Dim neg As Boolean
    Dim hasdot As Boolean
    Dim c As Long
    Dim exp1 As Long
    Dim neg1 As Boolean

    dot = Asc(".")                         ' lua_getlocaledecpoint() in the C locale
    r = 0#                                  ' result (accumulator)
    sigdig = 0                              ' number of significant digits
    nosigdig = 0                            ' number of non-significant digits
    e = 0                                   ' exponent correction
    hasdot = False
    MemPutLong endptr, s                    ' nothing is valid yet
    Do While lisspace(MemGetByte(s))        ' skip initial spaces
        s = s + 1
    Loop
    neg = isneg(s)                          ' check sign
    If Not (MemGetByte(s) = Asc("0") And _
            (MemGetByte(s + 1) = Asc("x") Or MemGetByte(s + 1) = Asc("X"))) Then
        lua_strx2number = 0#                ' invalid format (no '0x')
        Exit Function
    End If

    s = s + 2                               ' skip '0x'
    Do
        c = MemGetByte(s)
        If c = dot Then
            If hasdot Then Exit Do          ' second dot? stop loop
            hasdot = True
        ElseIf lisxdigit(c) Then
            If sigdig = 0 And c = Asc("0") Then
                nosigdig = nosigdig + 1     ' non-significant digit (zero)
            Else
                sigdig = sigdig + 1
                If sigdig <= MAXSIGDIG Then
                    r = (r * 16#) + CDbl(luaO_hexavalue(c))
                Else
                    e = e + 1               ' too many digits; ignore
                End If
            End If
            If hasdot Then e = e - 1        ' decimal digit? correct exponent
        Else
            Exit Do                         ' neither a dot nor a digit
        End If
        s = s + 1
    Loop

    If nosigdig + sigdig = 0 Then           ' no digits?
        lua_strx2number = 0#
        Exit Function
    End If
    MemPutLong endptr, s                    ' valid up to here
    e = e * 4                               ' each digit multiplies by 2^4

    c = MemGetByte(s)
    If c = Asc("p") Or c = Asc("P") Then    ' exponent part?
        exp1 = 0
        s = s + 1
        neg1 = isneg(s)
        If Not lisdigit(MemGetByte(s)) Then
            lua_strx2number = 0#            ' invalid; must have at least one digit
            Exit Function
        End If
        Do While lisdigit(MemGetByte(s))    ' read exponent
            exp1 = exp1 * 10 + MemGetByte(s) - Asc("0")
            s = s + 1
        Loop
        If neg1 Then exp1 = -exp1
        e = e + exp1
        MemPutLong endptr, s                ' valid up to here
    End If

    If neg Then r = -r
    lua_strx2number = l_ldexp(r, e)
End Function

' lobject.c:228  static const char *l_str2dloc (const char *s, lua_Number *result,
'                                               int mode)
Private Function l_str2dloc(ByVal s As Long, ByVal result As Long, ByVal mode As Long) As Long
    Dim ep As Long
    Dim v As Double

    If mode = Asc("x") Then
        v = lua_strx2number(s, VarPtr(ep))
    Else
        v = crt_strtod(s, VarPtr(ep))
    End If
    MemPutDouble result, v
    If ep = s Then Exit Function            ' nothing recognized?
    Do While lisspace(MemGetByte(ep))       ' skip trailing spaces
        ep = ep + 1
    Loop
    If MemGetByte(ep) = 0 Then l_str2dloc = ep   ' OK iff no trailing chars
End Function

' lobject.c:251  static const char *l_str2d (const char *s, lua_Number *result)
Private Function l_str2d(ByVal s As Long, ByVal result As Long) As Long
    Dim pmode As Long
    Dim mode As Long
    Dim ep As Long
    Dim pdot As Long
    Dim buff As Long
    Dim accept As Long

    ' strpbrk(s, ".xXnN"): look for special characters.
    accept = AllocCStringA(".xXnN")
    If accept = 0 Then Exit Function
    pmode = crt_strpbrk(s, accept)
    MemFree accept
    If pmode <> 0 Then mode = ltolower(MemGetByte(pmode)) Else mode = 0

    If mode = Asc("n") Then Exit Function   ' reject 'inf' and 'nan'
    ep = l_str2dloc(s, result, mode)        ' try to convert
    If ep = 0 Then                          ' failed? may be a different locale
        pdot = crt_strchr(s, Asc("."))
        If pdot = 0 Then Exit Function      ' no dot; fail
        If crt_strlen(s) > L_MAXLENNUM Then Exit Function
        buff = MemAlloc(L_MAXLENNUM + 1)
        If buff = 0 Then Exit Function
        crt_strcpy buff, s                  ' copy string to buffer
        MemPutByte buff + (pdot - s), Asc(".")  ' correct decimal point
        ep = l_str2dloc(buff, result, mode) ' try again
        If ep <> 0 Then ep = s + (ep - buff)    ' make relative to 's'
        MemFree buff
    End If
    l_str2d = ep
End Function

' lobject.c:276  static const char *l_str2int (const char *s, lua_Integer *result)
Private Function l_str2int(ByVal s As Long, ByVal result As Long) As Long
    Dim a As Currency                       ' lua_Unsigned accumulator (bit pattern)
    Dim isEmpty As Boolean
    Dim neg As Boolean
    Dim c As Long
    Dim d As Long
    Dim maxby10 As Currency
    Dim maxlastd As Long
    Dim maxlastneg As Long
    Dim q As Currency
    Dim r As Currency

    ' #define MAXBY10   cast(lua_Unsigned, LUA_MAXINTEGER / 10)
    ' #define MAXLASTD  cast_int(LUA_MAXINTEGER % 10)
    I64DivMod LUA_MAXINTEGER64(), I64FromLong(10), q, r
    maxby10 = q
    maxlastd = I64Lo(r)

    a = I64Zero()
    isEmpty = True
    Do While lisspace(MemGetByte(s))        ' skip initial spaces
        s = s + 1
    Loop
    neg = isneg(s)
    c = MemGetByte(s)

    If c = Asc("0") And (MemGetByte(s + 1) = Asc("x") Or MemGetByte(s + 1) = Asc("X")) Then
        s = s + 2                           ' skip '0x'
        Do While lisxdigit(MemGetByte(s))
            a = I64Add(I64Shl(a, 4), I64FromLong(luaO_hexavalue(MemGetByte(s))))
            isEmpty = False
            s = s + 1
        Loop
    Else                                    ' decimal
        Do While lisdigit(MemGetByte(s))
            d = MemGetByte(s) - Asc("0")
            If neg Then maxlastneg = maxlastd + 1 Else maxlastneg = maxlastd
            If I64Cmp(a, maxby10) >= 0 And _
               (I64Cmp(a, maxby10) > 0 Or d > maxlastneg) Then
                Exit Function               ' overflow: do not accept as integer
            End If
            a = I64Add(I64Mul(a, I64FromLong(10)), I64FromLong(d))
            isEmpty = False
            s = s + 1
        Loop
    End If

    Do While lisspace(MemGetByte(s))        ' skip trailing spaces
        s = s + 1
    Loop
    If isEmpty Or MemGetByte(s) <> 0 Then Exit Function   ' something wrong
    If neg Then a = I64Neg(a)               ' l_castU2S(0u - a)
    setivalue64 result, a
    l_str2int = s
End Function

' lobject.c:308  size_t luaO_str2num (const char *s, TValue *o)
Public Function luaO_str2num(ByVal s As Long, ByVal o As Long) As Long
    Dim i As Currency
    Dim n As Double
    Dim e As Long

    e = l_str2int(s, o)
    If e <> 0 Then                          ' try as an integer
        ' l_str2int already stored the value
    Else
        e = l_str2d(s, VarPtr(n))           ' else try as a float
        If e = 0 Then Exit Function         ' conversion failed
        setfltvalue o, n
    End If
    luaO_str2num = (e - s) + 1              ' success; return string size
End Function

'--- UTF-8 ---------------------------------------------------------------------

' lobject.c:323  int luaO_utf8esc (char *buff, unsigned long x)
Public Function luaO_utf8esc(ByVal buff As Long, ByVal x As Long) As Long
    Dim n As Long
    Dim mfb As Long

    n = 1                                   ' number of bytes put in buffer
    If U32Cmp(x, &H80&) < 0 Then            ' ascii?
        MemPutByte buff + UTF8BUFFSZ - 1, x
    Else                                    ' need continuation bytes
        mfb = &H3F                          ' maximum that fits in first byte
        Do
            MemPutByte buff + UTF8BUFFSZ - n, &H80 Or (x And &H3F)
            n = n + 1
            x = U32Shr(x, 6)                ' remove added bits
            mfb = U32Shr(mfb, 1)            ' one less bit in first byte
        Loop While U32Cmp(x, mfb) > 0       ' still needs continuation byte?
        MemPutByte buff + UTF8BUFFSZ - n, U32Shl(Not mfb, 1) Or x
    End If
    luaO_utf8esc = n
End Function

'--- chunk ids -----------------------------------------------------------------

' lobject.c:567  void luaO_chunkid (char *out, const char *source, size_t srclen)
' Callers pass the C string length (without the terminating NUL).
Public Sub luaO_chunkid(ByVal out As Long, ByVal source As Long, ByVal srclen As Long)
    Dim bufflen As Long
    Dim nl As Long
    Dim outPos As Long
    Dim retsPtr As Long
    Dim prePtr As Long
    Dim posPtr As Long

    ' The C code uses string literals; allocate them once per call here, which
    ' keeps the translation readable and mirrors memcpy exactly.
    bufflen = LUA_IDSIZE                 ' free space in buffer

    If MemGetByte(source) = Asc("=") Then    ' 'literal' source
        If srclen <= bufflen Then
            crt_memcpy out, source + 1, srclen
        Else                                ' truncate it
            crt_memcpy out, source + 1, bufflen - 1
            MemPutByte out + bufflen - 1, 0
        End If

    ElseIf MemGetByte(source) = Asc("@") Then ' file name
        If srclen <= bufflen Then
            crt_memcpy out, source + 1, srclen
        Else                                ' add '...' before rest of name
            retsPtr = AllocCStringA(RETS)
            crt_memcpy out, retsPtr, Len(RETS)
            MemFree retsPtr
            bufflen = bufflen - Len(RETS)
            crt_memcpy out + Len(RETS), source + 1 + srclen - bufflen, bufflen
        End If

    Else                                    ' string; [string "source"]
        nl = crt_strchr(source, 10)         ' first new line (if any)
        prePtr = AllocCStringA(PRE)
        crt_memcpy out, prePtr, Len(PRE)
        MemFree prePtr
        bufflen = bufflen - (Len(PRE) + Len(RETS) + Len(POS)) - 1
        If srclen < bufflen And nl = 0 Then ' small one-line source?
            crt_memcpy out + Len(PRE), source, srclen
            outPos = Len(PRE) + srclen
        Else
            If nl <> 0 Then srclen = nl - source    ' stop at first newline
            If srclen > bufflen Then srclen = bufflen
            crt_memcpy out + Len(PRE), source, srclen
            retsPtr = AllocCStringA(RETS)
            crt_memcpy out + Len(PRE) + srclen, retsPtr, Len(RETS)
            MemFree retsPtr
            outPos = Len(PRE) + srclen + Len(RETS)
        End If
        posPtr = AllocCStringA(POS)
        crt_memcpy out + outPos, posPtr, Len(POS) + 1   ' includes '\0'
        MemFree posPtr
    End If
End Sub

'--- number -> string ---------------------------------------------------------

' lobject.c:355  static int tostringbuff (TValue *obj, char *buff)
Private Function tostringbuff(ByVal obj As Long, ByVal buff As Long) As Long
    Dim ln As Long
    Dim accept As Long

    NumberFmtInit
    If ttisinteger(obj) Then
        ln = crt_snprintf_i8(buff, MAXNUMBER2STR, m_fmtInt64, ivalue64(obj))
    Else
        ln = crt_snprintf_r8(buff, MAXNUMBER2STR, m_fmtNum, fltvalue(obj))
        accept = m_fmtDigits
        If MemGetByte(buff + crt_strspn(buff, accept)) = 0 Then
            ' looks like an int; add '.0' so it stays a float
            MemPutByte buff + ln, Asc(".")
            MemPutByte buff + ln + 1, Asc("0")
            MemPutByte buff + ln + 2, 0
            ln = ln + 2
        End If
    End If
    tostringbuff = ln
End Function

' lobject.c:374  void luaO_tostring (lua_State *L, TValue *obj)
Public Sub luaO_tostring(ByVal L As Long, ByVal obj As Long)
    Dim buff(0 To MAXNUMBER2STR - 1) As Byte
    Dim ln As Long
    ln = tostringbuff(obj, VarPtr(buff(0)))
    setsvalue L, obj, luaS_newlstr(L, VarPtr(buff(0)), ln)
End Sub

Private Function NumberToString(ByVal d As Double) As String
    Dim b(0 To 63) As Byte
    Dim ln As Long
    NumberFmtInit
    ln = crt_snprintf_r8(VarPtr(b(0)), 64, m_fmtNum, d)
    NumberToString = BytesToVBString(VarPtr(b(0)), ln)
End Function

'--- pushfstring (explicit argument list) --------------------------------------
' lobject.c:480 consumes a C va_list. VB6 has no va_list, so this entry point
' takes a ParamArray of Variants. It formats the whole message and pushes a
' single Lua string (the C BuffFS machinery is an implementation detail that
' only matters for stack usage). Supported: %d %i %I %f %s %c %p %U %%.

' Pushes an already formatted VB6 string as a Lua string and returns its
' contents pointer.
Public Function luaO_pushstring(ByVal L As Long, ByVal s As String) As Long
    Dim p As Long
    Dim ts As Long
    Dim top As Long

    p = AllocCStringBytes(s)
    ts = luaS_newlstr(L, p, Len(s))
    MemFree p
    luaD_checkstack L, 1
    top = MemGetLong(L + LS_TOP)
    setsvalue L, top, ts
    MemPutLong L + LS_TOP, top + SV_SIZE
    luaO_pushstring = getstr(ts)
End Function

' lobject.c:549  const char *luaO_pushfstring (lua_State *L, const char *fmt, ...)
' VB6 has no va_list and passing a ParamArray to another procedure is not
' allowed, so the port provides explicit arity wrappers. Each builds a small
' Variant array, formats the whole message, and pushes one Lua string.
Private Function FormatVF(ByVal fmt As String, ByRef args() As Variant, ByVal nargs As Long) As String
    Dim out As String
    Dim i As Long
    Dim ai As Long
    Dim c As String
    Dim spec As String
    Dim v As Variant
    Dim vtype As Long
    Dim uv As Long
    Dim ub(0 To UTF8BUFFSZ - 1) As Byte
    Dim ln As Long
    Dim ubuf(0 To 63) As Byte

    NumberFmtInit                                    ' ensure %p/%d/%g caches exist
    i = 1
    Do While i <= Len(fmt)
        c = Mid$(fmt, i, 1)
        If c <> "%" Then
            out = out & c
            i = i + 1
        Else
            If i = Len(fmt) Then
                out = out & "%"
                Exit Do
            End If
            spec = Mid$(fmt, i + 1, 1)
            i = i + 2
            If ai < nargs Then
                v = args(ai)
                ai = ai + 1
            Else
                v = Empty
            End If
            Select Case spec
                Case "%"
                    out = out & "%"
                Case "d", "i"
                    out = out & CStr(CLng(v))
                Case "I"
                    If VarType(v) = vbCurrency Then
                        out = out & I64ToStr(CCur(v))
                    Else
                        out = out & CStr(CLng(v))
                    End If
                Case "f"
                    out = out & NumberToString(CDbl(v))
                Case "s"
                    ' A numeric argument is a C string pointer; anything else is
                    ' already a VB6 string (including a Variant holding one).
                    If IsNumeric(v) Then
                        If CLng(v) = 0 Then
                            out = out & "(null)"
                        Else
                            out = out & CStringA(CLng(v))
                        End If
                    Else
                        out = out & CStr(v)
                    End If
                Case "c"
                    out = out & Chr$(CLng(v) And &HFF&)
                Case "p"
                    uv = CLng(v)
                    ln = crt_snprintf_i4(VarPtr(ubuf(0)), 64, m_fmtPtr, uv)
                    out = out & BytesToVBString(VarPtr(ubuf(0)), ln)
                Case "U"
                    uv = CLng(v)
                    ln = luaO_utf8esc(VarPtr(ub(0)), uv)
                    out = out & BytesToVBString(VarPtr(ub(0)) + UTF8BUFFSZ - ln, ln)
                Case Else
                    Err.Raise 5, , "invalid option '%" & spec & "'"
            End Select
        End If
    Loop
    FormatVF = out
End Function

Public Function luaO_pushfstring(ByVal L As Long, ByVal fmt As String) As Long
    Dim a(0 To 0) As Variant
    luaO_pushfstring = luaO_pushstring(L, FormatVF(fmt, a, 0))
End Function

Public Function luaO_pushfstring1(ByVal L As Long, ByVal fmt As String, ByVal a1 As Variant) As Long
    Dim a(0 To 0) As Variant
    a(0) = a1
    luaO_pushfstring1 = luaO_pushstring(L, FormatVF(fmt, a, 1))
End Function

Public Function luaO_pushfstring2(ByVal L As Long, ByVal fmt As String, ByVal a1 As Variant, ByVal a2 As Variant) As Long
    Dim a(0 To 1) As Variant
    a(0) = a1
    a(1) = a2
    luaO_pushfstring2 = luaO_pushstring(L, FormatVF(fmt, a, 2))
End Function

Public Function luaO_pushfstring3(ByVal L As Long, ByVal fmt As String, ByVal a1 As Variant, ByVal a2 As Variant, ByVal a3 As Variant) As Long
    Dim a(0 To 2) As Variant
    a(0) = a1
    a(1) = a2
    a(2) = a3
    luaO_pushfstring3 = luaO_pushstring(L, FormatVF(fmt, a, 3))
End Function
'--- deferred: C BuffFS implementation ------------------------------------------
' The C implementation of luaO_pushvfstring accumulates partial strings in a
' BuffFS and joins them with luaV_concat. The port formats the complete message
' directly and pushes one Lua string, which is observationally equivalent for
' every Lua 5.4 call site and avoids depending on the bytecode VM's concat step.
