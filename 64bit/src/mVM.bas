Attribute VB_Name = "mVM"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\lvm.c (1758 lines)
' Header : lvm.h
' Role   : Virtual machine: instruction dispatch and execution
' Status : COMPLETE (helpers + dispatch loop; verified by TestExec)
'
' Do not rename this module: the translation ledger and the porting guide
' reference it by this name. Keep the C function names (VB6 is case-insensitive).
'
' Function checklist (source line, C name):
'   [x]    90  l_strton
'   [x]   105  luaV_tonumber_
'   [x]   123  luaV_flttointeger
'   [x]   139  luaV_tointegerns
'   [x]   154  luaV_tointeger
'   [x]   178  forlimit
'   [x]   208  forprep
'   [x]   268  floatforloop
'   [x]   289  luaV_finishget
'   [x]   332  luaV_finishset
'   [x]   381  l_strcmp
'   [x]   416  LTintfloat
'   [x]   433  LEintfloat
'   [x]   450  LTfloatint
'   [x]   467  LEfloatint
'   [x]   483  LTnum
'   [x]   505  LEnum
'   [x]   527  lessthanothers
'   [x]   539  luaV_lessthan
'   [x]   549  lessequalothers
'   [x]   561  luaV_lessequal
'   [x]   572  luaV_equalobj
'   [x]   632  copy2buff
'   [x]   647  luaV_concat
'   [x]   694  luaV_objlen
'   [x]   729  luaV_idiv
'   [x]   749  luaV_mod
'   [x]   767  luaV_modf
'   [x]   781  luaV_shiftl
'   [x]   797  pushclosure
'   [x]   818  luaV_finishOp
'   [x]  1155  luaV_execute
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'===============================================================================
Option Explicit

' (translation starts here)

'--- float -> integer coercion (lvm.c:123-148) --------------------------------
' F2Imod (lvm.h:43-47)
Public Const F2Ieq As Long = 0
Public Const F2Ifloor As Long = 1
Public Const F2Iceil As Long = 2

' lvm.h:36  #define LUA_FLOORN2I F2Ieq (default; not overridden in luaconf.h)
Public Const LUA_FLOORN2I As Long = F2Ieq

' lvm.c:775  NBITS = sizeof(lua_Integer) * CHAR_BIT = 32
Public Const NBITS As Long = 64

' lvm.c:49  #define MAXTAGLOOP 2000
Private Const MAXTAGLOOP As Long = 2000

' lvm.c:123  int luaV_flttointeger (lua_Number n, lua_Integer *p, F2Imod mode)
Public Function luaV_flttointeger(ByVal n As Double, ByRef p As Long, ByVal mode As Long) As Boolean
    Dim f As Double
    f = l_floor(n)
    If n <> f Then                       ' not an integral value?
        If mode = F2Ieq Then Exit Function
        If mode = F2Iceil Then f = f + 1# ' convert floor to ceil
    End If
    luaV_flttointeger = lua_numbertointeger(f, p)
End Function

' lvm.c:139  int luaV_tointegerns (const TValue *obj, lua_Integer *p, F2Imod mode)
Public Function luaV_tointegerns(ByVal obj As Long, ByRef p As Long, ByVal mode As Long) As Boolean
    If ttisfloat(obj) Then
        luaV_tointegerns = luaV_flttointeger(fltvalue(obj), p, mode)
    ElseIf ttisinteger(obj) Then
        p = ivalue(obj)
        luaV_tointegerns = True
    Else
        luaV_tointegerns = False
    End If
End Function

' #define LUA_FLOORN2I F2Ifloor (lvm.c)
' #define tonumberns(o,n) \
'   (ttisfloat(o) ? ((n) = fltvalue(o), 1) : \
'   (ttisinteger(o) ? ((n) = cast_num(ivalue(o)), 1) : 0))
Public Function tonumberns(ByVal o As Long, ByRef n As Double) As Boolean
    If ttisfloat(o) Then
        n = fltvalue(o)
        tonumberns = True
    ElseIf ttisinteger(o) Then
        n = I64ToDouble(ivalue64(o))
        tonumberns = True
    End If
End Function

' #define tointegerns(o,i) \
'   (l_likely(ttisinteger(o)) ? (*(i) = ivalue(o), 1) \
'                           : luaV_tointegerns(o,i,LUA_FLOORN2I))
Public Function tointegerns(ByVal o As Long, ByRef i As Long) As Boolean
    If ttisinteger(o) Then
        i = ivalue(o)
        tointegerns = True
    Else
        tointegerns = luaV_tointegerns(o, i, LUA_FLOORN2I)
    End If
End Function

' lvm.c:154  int luaV_tointeger (const TValue *obj, lua_Integer *p, F2Imod mode)
' The string coercion path (l_strton) needs luaO_str2num and a TValue; it is
' implemented here because l_strton only depends on mObjectLib.
Public Function luaV_tointeger(ByVal obj As Long, ByRef p As Long, ByVal mode As Long) As Boolean
    Dim tv(0 To TV_SIZE - 1) As Byte
    If ttisstring(obj) Then
        If luaO_str2num(getstr(tsvalue(obj)), VarPtr(tv(0))) <> 0 Then
            luaV_tointeger = luaV_tointegerns(VarPtr(tv(0)), p, mode)
        Else
            luaV_tointeger = False
        End If
    Else
        luaV_tointeger = luaV_tointegerns(obj, p, mode)
    End If
End Function

'--- integer arithmetic (lvm.c:729-790) ---------------------------------------

' lvm.c:729  lua_Integer luaV_idiv (lua_State *L, lua_Integer m, lua_Integer n)
Public Function luaV_idiv(ByVal L As Long, ByVal m As Long, ByVal n As Long) As Long
    Dim q As Long
    If n = 0 Or n = -1 Then              ' special cases: 0 or -1
        If n = 0 Then
            luaG_runerror L, "attempt to divide by zero"
            Exit Function
        End If
        luaV_idiv = NegW32(m)            ' n == -1; avoid overflow
    Else
        q = m \ n                        ' C division (truncates)
        ' (m ^ n) < 0 means the exact quotient would be negative;
        ' correct it when the division was not exact.
        If ((m Xor n) < 0) And ((m Mod n) <> 0) Then q = SubW32(q, 1)
        luaV_idiv = q
    End If
End Function

' lvm.c:749  lua_Integer luaV_mod (lua_State *L, lua_Integer m, lua_Integer n)
Public Function luaV_mod(ByVal L As Long, ByVal m As Long, ByVal n As Long) As Long
    Dim r As Long
    If n = 0 Or n = -1 Then              ' special cases: 0 or -1
        If n = 0 Then
            luaG_runerror L, "attempt to perform 'n%%0'"
            Exit Function
        End If
        luaV_mod = 0                     ' m % -1 == 0
    Else
        r = m Mod n
        If r <> 0 And ((r Xor n) < 0) Then r = AddW32(r, n)
        luaV_mod = r
    End If
End Function

' lvm.c:767  lua_Number luaV_modf (lua_State *L, lua_Number m, lua_Number n)
' luai_nummod (llimits.h:332): fmod, corrected when 'trunc' != 'floor'.
Public Function luaV_modf(ByVal L As Long, ByVal m As Double, ByVal n As Double) As Double
    Dim r As Double
    r = l_fmod(m, n)
    If l_lt(0#, r) Then
        If l_lt(n, 0#) Then r = l_add(r, n)
    ElseIf l_lt(r, 0#) Then
        If l_lt(0#, n) Then r = l_add(r, n)
    End If
    luaV_modf = r
End Function

' lvm.c:781  lua_Integer luaV_shiftl (lua_Integer x, lua_Integer y)
Public Function luaV_shiftl(ByVal x As Long, ByVal y As Long) As Long
    If y < 0 Then                        ' shift right?
        If y <= -NBITS Then
            luaV_shiftl = 0
        Else
            luaV_shiftl = U32Shr(x, NegW32(y))
        End If
    Else                                 ' shift left
        If y >= NBITS Then
            luaV_shiftl = 0
        Else
            luaV_shiftl = U32Shl(x, y)
        End If
    End If
End Function

' #define luaV_shiftr(x,y) luaV_shiftl(x,intop(-, 0, y))
Public Function luaV_shiftr(ByVal x As Long, ByVal y As Long) As Long
    luaV_shiftr = luaV_shiftl(x, NegW32(y))
End Function

'=========================== 64-bit integer operations ==========================

Public Function luaV_idiv64(ByVal L As Long, ByVal m As Currency, ByVal n As Currency) As Currency
    Dim q As Currency
    Dim r As Currency
    If I64IsZero(n) Or I64Eq(n, I64MinusOne()) Then     ' special cases: 0 or -1
        If I64IsZero(n) Then
            luaG_runerror L, "attempt to divide by zero"
            Exit Function
        End If
        luaV_idiv64 = I64Neg(m)              ' n == -1; avoid overflow
    Else
        I64DivMod m, n, q, r                 ' C division (truncates)
        If ((I64IsNeg(m) Xor I64IsNeg(n)) And Not I64IsZero(r)) Then
            q = I64Sub(q, I64One())
        End If
        luaV_idiv64 = q
    End If
End Function

Public Function luaV_mod64(ByVal L As Long, ByVal m As Currency, ByVal n As Currency) As Currency
    Dim q As Currency
    Dim r As Currency
    If I64IsZero(n) Or I64Eq(n, I64MinusOne()) Then     ' special cases: 0 or -1
        If I64IsZero(n) Then
            luaG_runerror L, "attempt to perform 'n%%0'"
            Exit Function
        End If
        luaV_mod64 = I64Zero()               ' m % -1 == 0
    Else
        I64DivMod m, n, q, r
        If Not I64IsZero(r) And (I64IsNeg(r) Xor I64IsNeg(n)) Then
            r = I64Add(r, n)
        End If
        luaV_mod64 = r
    End If
End Function

' Logical shifts, 64-bit counts. C's intop(>>) shifts a lua_Unsigned.
Public Function luaV_shiftl64(ByVal x As Currency, ByVal y As Currency) As Currency
    Dim n As Long
    If I64IsNeg(y) Then                      ' shift right?
        If I64Cmp(y, I64FromLong(-64)) <= 0 Then
            luaV_shiftl64 = I64Zero()
        Else
            n = I64Lo(I64Neg(y))
            luaV_shiftl64 = I64Shr(x, n)
        End If
    Else                                     ' shift left
        If I64Cmp(y, I64FromLong(64)) >= 0 Then
            luaV_shiftl64 = I64Zero()
        Else
            n = I64Lo(y)
            luaV_shiftl64 = I64Shl(x, n)
        End If
    End If
End Function

Public Function luaV_shiftr64(ByVal x As Currency, ByVal y As Currency) As Currency
    luaV_shiftr64 = luaV_shiftl64(x, I64Neg(y))
End Function

Public Function luaV_flttointeger64(ByVal n As Double, ByRef p As Currency, ByVal mode As Long) As Boolean
    Dim f As Double
    Dim ok As Boolean
    f = l_floor(n)
    If l_lt(n, f) Or l_lt(f, n) Then         ' not an integral value? (NaN-safe)
        If mode = F2Ieq Then Exit Function
        If mode = F2Iceil Then f = l_add(f, 1#)
    End If
    p = I64FromDouble(f, ok)
    luaV_flttointeger64 = ok
End Function

Public Function luaV_tointegerns64(ByVal obj As Long, ByRef p As Currency, ByVal mode As Long) As Boolean
    If ttisfloat(obj) Then
        luaV_tointegerns64 = luaV_flttointeger64(fltvalue(obj), p, mode)
    ElseIf ttisinteger(obj) Then
        p = ivalue64(obj)
        luaV_tointegerns64 = True
    Else
        luaV_tointegerns64 = False
    End If
End Function

Public Function tointegerns64(ByVal o As Long, ByRef i As Currency) As Boolean
    If ttisinteger(o) Then
        i = ivalue64(o)
        tointegerns64 = True
    Else
        tointegerns64 = luaV_tointegerns64(o, i, LUA_FLOORN2I)
    End If
End Function

Public Function luaV_tointeger64(ByVal obj As Long, ByRef p As Currency, ByVal mode As Long) As Boolean
    Dim tv(0 To TV_SIZE - 1) As Byte
    If ttisstring(obj) Then
        If luaO_str2num(getstr(tsvalue(obj)), VarPtr(tv(0))) <> 0 Then
            luaV_tointeger64 = luaV_tointegerns64(VarPtr(tv(0)), p, mode)
        Else
            luaV_tointeger64 = False
        End If
    Else
        luaV_tointeger64 = luaV_tointegerns64(obj, p, mode)
    End If
End Function

' True when the 64-bit integer is exactly representable as a Double.
Private Function l_intfitsf64(ByVal i As Currency) As Boolean
    Dim d As Double
    Dim back As Currency
    Dim ok As Boolean
    d = I64ToDouble(i)
    back = I64FromDouble(d, ok)
    l_intfitsf64 = ok And I64Eq(back, i)
End Function

'--- string/number coercion (lvm.c:90-158) -------------------------------------

' #define cvt2num(o) ttisstring(o); #define cvt2str(o) ttisnumber(o)
' lvm.c:90  static int l_strton (const TValue *obj, TValue *result)
Private Function l_strton(ByVal obj As Long, ByVal result As Long) As Boolean
    Dim st As Long
    If Not ttisstring(obj) Then Exit Function
    st = tsvalue(obj)
    l_strton = (luaO_str2num(getstr(st), result) = tsslen(st) + 1)
End Function

' lvm.c:105  int luaV_tonumber_ (const TValue *obj, lua_Number *n)
Public Function luaV_tonumber_(ByVal obj As Long, ByRef n As Double) As Boolean
    Dim v(0 To TV_SIZE - 1) As Byte
    If ttisinteger(obj) Then
        n = I64ToDouble(ivalue64(obj))
        luaV_tonumber_ = True
    ElseIf l_strton(obj, VarPtr(v(0))) Then
        n = nvalue(VarPtr(v(0)))
        luaV_tonumber_ = True
    End If
End Function

' #define tonumber(o,n) (ttisfloat(o) ? ... : luaV_tonumber_(o,n))
Public Function tonumber(ByVal obj As Long, ByRef n As Double) As Boolean
    If ttisfloat(obj) Then
        n = fltvalue(obj)
        tonumber = True
    Else
        tonumber = luaV_tonumber_(obj, n)
    End If
End Function

' #define l_intfitsf(i) 1  (every 32-bit integer is exact as a double here)
Private Function l_intfitsf(ByVal i As Long) As Boolean
    l_intfitsf = True
End Function

'--- numeric comparisons (lvm.c:416-521) ---------------------------------------

Private Function LTintfloat(ByVal i As Long, ByVal f As Double) As Boolean
    Dim fi As Long
    If l_intfitsf(i) Then
        LTintfloat = l_lt(CDbl(i), f)
    ElseIf luaV_flttointeger(f, fi, F2Iceil) Then
        LTintfloat = (i < fi)
    Else
        LTintfloat = l_lt(0#, f)
    End If
End Function

Private Function LEintfloat(ByVal i As Long, ByVal f As Double) As Boolean
    Dim fi As Long
    If l_intfitsf(i) Then
        LEintfloat = l_le(CDbl(i), f)
    ElseIf luaV_flttointeger(f, fi, F2Ifloor) Then
        LEintfloat = (i <= fi)
    Else
        LEintfloat = l_lt(0#, f)
    End If
End Function

Private Function LTfloatint(ByVal f As Double, ByVal i As Long) As Boolean
    Dim fi As Long
    If l_intfitsf(i) Then
        LTfloatint = l_lt(f, CDbl(i))
    ElseIf luaV_flttointeger(f, fi, F2Ifloor) Then
        LTfloatint = (fi < i)
    Else
        LTfloatint = l_lt(f, 0#)
    End If
End Function

Private Function LEfloatint(ByVal f As Double, ByVal i As Long) As Boolean
    Dim fi As Long
    If l_intfitsf(i) Then
        LEfloatint = l_le(f, CDbl(i))
    ElseIf luaV_flttointeger(f, fi, F2Iceil) Then
        LEfloatint = (fi <= i)
    Else
        LEfloatint = l_lt(f, 0#)
    End If
End Function

Private Function LTintfloat64(ByVal i As Currency, ByVal f As Double) As Boolean
    Dim fi As Currency
    If l_intfitsf64(i) Then
        LTintfloat64 = l_lt(I64ToDouble(i), f)
    ElseIf luaV_flttointeger64(f, fi, F2Iceil) Then
        LTintfloat64 = (I64Cmp(i, fi) < 0)
    Else
        LTintfloat64 = l_lt(0#, f)
    End If
End Function

Private Function LEintfloat64(ByVal i As Currency, ByVal f As Double) As Boolean
    Dim fi As Currency
    If l_intfitsf64(i) Then
        LEintfloat64 = l_le(I64ToDouble(i), f)
    ElseIf luaV_flttointeger64(f, fi, F2Ifloor) Then
        LEintfloat64 = (I64Cmp(i, fi) <= 0)
    Else
        LEintfloat64 = l_lt(0#, f)
    End If
End Function

Private Function LTfloatint64(ByVal f As Double, ByVal i As Currency) As Boolean
    Dim fi As Currency
    If l_intfitsf64(i) Then
        LTfloatint64 = l_lt(f, I64ToDouble(i))
    ElseIf luaV_flttointeger64(f, fi, F2Ifloor) Then
        LTfloatint64 = (I64Cmp(fi, i) < 0)
    Else
        LTfloatint64 = l_lt(f, 0#)
    End If
End Function

Private Function LEfloatint64(ByVal f As Double, ByVal i As Currency) As Boolean
    Dim fi As Currency
    If l_intfitsf64(i) Then
        LEfloatint64 = l_le(f, I64ToDouble(i))
    ElseIf luaV_flttointeger64(f, fi, F2Iceil) Then
        LEfloatint64 = (I64Cmp(fi, i) <= 0)
    Else
        LEfloatint64 = l_lt(f, 0#)
    End If
End Function

Private Function LTnum(ByVal l As Long, ByVal r As Long) As Boolean
    If ttisinteger(l) Then
        If ttisinteger(r) Then
            LTnum = (I64Cmp(ivalue64(l), ivalue64(r)) < 0)
        Else
            LTnum = LTintfloat64(ivalue64(l), fltvalue(r))
        End If
    Else
        If ttisfloat(r) Then
            LTnum = l_lt(fltvalue(l), fltvalue(r))
        Else
            LTnum = LTfloatint64(fltvalue(l), ivalue64(r))
        End If
    End If
End Function

Private Function LEnum(ByVal l As Long, ByVal r As Long) As Boolean
    If ttisinteger(l) Then
        If ttisinteger(r) Then
            LEnum = (I64Cmp(ivalue64(l), ivalue64(r)) <= 0)
        Else
            LEnum = LEintfloat64(ivalue64(l), fltvalue(r))
        End If
    Else
        If ttisfloat(r) Then
            LEnum = l_le(fltvalue(l), fltvalue(r))
        Else
            LEnum = LEfloatint64(fltvalue(l), ivalue64(r))
        End If
    End If
End Function

' lvm.c:381  static int l_strcmp (const TString *ts1, const TString *ts2)
' C uses strcoll per NUL-delimited segment to support locales; in the C locale
' a byte-wise comparison over the full lengths is equivalent.
Private Function l_strcmp(ByVal ts1 As Long, ByVal ts2 As Long) As Long
    Dim l1 As Long
    Dim l2 As Long
    Dim n As Long
    Dim i As Long
    Dim a As Long
    Dim b As Long

    l1 = tsslen(ts1)
    l2 = tsslen(ts2)
    n = l1
    If l2 < n Then n = l2
    For i = 0 To n - 1
        a = MemGetByte(getstr(ts1) + i)
        b = MemGetByte(getstr(ts2) + i)
        If a <> b Then
            l_strcmp = a - b
            Exit Function
        End If
    Next i
    If l1 < l2 Then
        l_strcmp = -1
    ElseIf l1 > l2 Then
        l_strcmp = 1
    Else
        l_strcmp = 0
    End If
End Function

' lvm.c:527  static int lessthanothers (lua_State *L, const TValue *l,
'                                      const TValue *r)
Private Function lessthanothers(ByVal L As Long, ByVal vl As Long, ByVal vr As Long) As Boolean
    If ttisstring(vl) And ttisstring(vr) Then
        lessthanothers = (l_strcmp(tsvalue(vl), tsvalue(vr)) < 0)
    Else
        lessthanothers = luaT_callorderTM(L, vl, vr, TM_LT)
    End If
End Function

' lvm.c:539  int luaV_lessthan (lua_State *L, const TValue *l, const TValue *r)
Public Function luaV_lessthan(ByVal L As Long, ByVal vl As Long, ByVal vr As Long) As Boolean
    If ttisnumber(vl) And ttisnumber(vr) Then
        luaV_lessthan = LTnum(vl, vr)
    Else
        luaV_lessthan = lessthanothers(L, vl, vr)
    End If
End Function

' lvm.c:549  static int lessequalothers (...)
Private Function lessequalothers(ByVal L As Long, ByVal vl As Long, ByVal vr As Long) As Boolean
    If ttisstring(vl) And ttisstring(vr) Then
        lessequalothers = (l_strcmp(tsvalue(vl), tsvalue(vr)) <= 0)
    Else
        lessequalothers = luaT_callorderTM(L, vl, vr, TM_LE)
    End If
End Function

' lvm.c:561  int luaV_lessequal (lua_State *L, const TValue *l, const TValue *r)
Public Function luaV_lessequal(ByVal L As Long, ByVal vl As Long, ByVal vr As Long) As Boolean
    If ttisnumber(vl) And ttisnumber(vr) Then
        luaV_lessequal = LEnum(vl, vr)
    Else
        luaV_lessequal = lessequalothers(L, vl, vr)
    End If
End Function

'--- equality (lvm.c:572) ------------------------------------------------------

' lvm.c:572  int luaV_equalobj (lua_State *L, const TValue *t1, const TValue *t2)
' L == 0 means raw equality (no metamethods).
Public Function luaV_equalobj(ByVal L As Long, ByVal t1 As Long, ByVal t2 As Long) As Boolean
    Dim tm As Long
    Dim i1 As Currency
    Dim i2 As Currency
    Dim mt1 As Long
    Dim mt2 As Long

    If L <> 0 Then protectTop L
    If ttypetag(t1) <> ttypetag(t2) Then
        If ttype(t1) <> ttype(t2) Or ttype(t1) <> LUA_TNUMBER Then Exit Function
        luaV_equalobj = luaV_tointegerns64(t1, i1, F2Ieq) And _
                        luaV_tointegerns64(t2, i2, F2Ieq) And _
                        I64Eq(i1, i2)
        Exit Function
    End If

    Select Case ttypetag(t1)
        Case LUA_VNUMINT
            luaV_equalobj = I64Eq(ivalue64(t1), ivalue64(t2))
            Exit Function
        Case LUA_VNUMFLT
            luaV_equalobj = l_eq(fltvalue(t1), fltvalue(t2))
            Exit Function
        Case LUA_VLIGHTUSERDATA
            luaV_equalobj = (pvalue(t1) = pvalue(t2))
            Exit Function
        Case LUA_VLCF, LUA_VLVBF
            luaV_equalobj = (fvalue(t1) = fvalue(t2))
            Exit Function
        Case LUA_VSHRSTR
            luaV_equalobj = (tsvalue(t1) = tsvalue(t2))
            Exit Function
        Case LUA_VLNGSTR
            luaV_equalobj = luaS_eqlngstr(tsvalue(t1), tsvalue(t2))
            Exit Function
        Case LUA_VUSERDATA
            If uvalue(t1) = uvalue(t2) Then
                luaV_equalobj = True
                Exit Function
            End If
            If L = 0 Then Exit Function
            mt1 = MemGetLong(uvalue(t1) + UD_METATABLE)
            mt2 = MemGetLong(uvalue(t2) + UD_METATABLE)
            tm = fasttm(L, mt1, TM_EQ)
            If tm = 0 Then tm = fasttm(L, mt2, TM_EQ)
        Case LUA_VTABLE
            If hvalue(t1) = hvalue(t2) Then
                luaV_equalobj = True
                Exit Function
            End If
            If L = 0 Then Exit Function
            mt1 = MemGetLong(hvalue(t1) + TB_METATABLE)
            mt2 = MemGetLong(hvalue(t2) + TB_METATABLE)
            tm = fasttm(L, mt1, TM_EQ)
            If tm = 0 Then tm = fasttm(L, mt2, TM_EQ)
        Case Else
            luaV_equalobj = (gcvalue(t1) = gcvalue(t2))
            Exit Function
    End Select

    If tm = 0 Then Exit Function
    luaT_callTMres L, tm, t1, t2, MemGetLong(L + LS_TOP)
    luaV_equalobj = Not l_isfalse(s2v(MemGetLong(L + LS_TOP)))
End Function

'--- concatenation (lvm.c:625-688) ---------------------------------------------

' #define tostring(L,o) (ttisstring(o) || (ttisnumber(o) && (luaO_tostring(L,o),1)))
Private Function tostringHelper(ByVal L As Long, ByVal o As Long) As Boolean
    If ttisstring(o) Then
        tostringHelper = True
    ElseIf ttisnumber(o) Then
        luaO_tostring L, o
        tostringHelper = True
    End If
End Function

' #define isemptystr(o) (ttisshrstring(o) && tsvalue(o)->shrlen == 0)
Private Function isemptystr(ByVal o As Long) As Boolean
    If ttisshrstring(o) Then
        isemptystr = (MemGetByte(tsvalue(o) + TS_SHRLEN) = 0)
    End If
End Function

' lvm.c:632  static void copy2buff (StkId top, int n, char *buff)
Private Sub copy2buff(ByVal top As Long, ByVal n As Long, ByVal buff As Long)
    Dim tl As Long
    Dim ts As Long
    Dim l As Long
    Do While n > 0
        ts = tsvalue(top - n * SV_SIZE)
        l = tsslen(ts)
        MemCopy buff + tl, getstr(ts), l
        tl = tl + l
        n = n - 1
    Loop
End Sub

' lvm.c:647  void luaV_concat (lua_State *L, int total)
Public Sub luaV_concat(ByVal L As Long, ByVal total As Long)
    Dim top As Long
    Dim n As Long
    Dim tl As Long
    Dim slen As Long
    Dim ts As Long
    Dim buff As Long

    If total = 1 Then Exit Sub
    Do
        top = MemGetLong(L + LS_TOP)
        n = 2
        If Not (ttisstring(s2v(top - 2 * SV_SIZE)) Or ttisnumber(s2v(top - 2 * SV_SIZE))) Or _
           Not tostringHelper(L, s2v(top - SV_SIZE)) Then
            luaT_tryconcatTM L
        ElseIf isemptystr(s2v(top - SV_SIZE)) Then
            ' second operand is empty: result is first operand
            tostringHelper L, s2v(top - 2 * SV_SIZE)
        ElseIf isemptystr(s2v(top - 2 * SV_SIZE)) Then
            setobjs2s L, top - 2 * SV_SIZE, top - SV_SIZE
        Else
            tl = tsslen(tsvalue(s2v(top - SV_SIZE)))
            n = 1
            Do While n < total
                If Not tostringHelper(L, s2v(top - (n + 1) * SV_SIZE)) Then Exit Do
                slen = tsslen(tsvalue(s2v(top - (n + 1) * SV_SIZE)))
                If U32Cmp(slen, SubW32(SubW32(MAX_SIZE, TS_SIZE), tl)) >= 0 Then
                    MemPutLong L + LS_TOP, top - total * SV_SIZE
                    luaG_runerror L, "string length overflow"
                End If
                tl = tl + slen
                n = n + 1
            Loop
            If tl <= LUAI_MAXSHORTLEN Then
                buff = MemAlloc(LUAI_MAXSHORTLEN)
                copy2buff top, n, buff
                ts = luaS_newlstr(L, buff, tl)
                MemFree buff
            Else
                ts = luaS_createlngstrobj(L, tl)
                copy2buff top, n, getlngstr(ts)
            End If
            setsvalue2s L, top - n * SV_SIZE, ts
        End If
        total = total - (n - 1)
        MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) - (n - 1) * SV_SIZE
    Loop While total > 1
End Sub

' lvm.c:694  void luaV_objlen (lua_State *L, StkId ra, const TValue *rb)
Public Sub luaV_objlen(ByVal L As Long, ByVal ra As Long, ByVal rb As Long)
    Dim tm As Long
    Dim h As Long
    Dim msg As Long

    protectTop L
    Select Case ttypetag(rb)
        Case LUA_VTABLE
            h = hvalue(rb)
            tm = fasttm(L, MemGetLong(h + TB_METATABLE), TM_LEN)
            If tm = 0 Then
                setivalue64 s2v(ra), I64FromLong(luaH_getn(h))
                Exit Sub
            End If
        Case LUA_VSHRSTR
            setivalue64 s2v(ra), I64FromLong(MemGetByte(tsvalue(rb) + TS_SHRLEN))
            Exit Sub
        Case LUA_VLNGSTR
            setivalue64 s2v(ra), I64FromLong(MemGetLong(tsvalue(rb) + TS_U))
            Exit Sub
        Case Else
            tm = luaT_gettmbyobj(L, rb, TM_LEN)
            If ttisnil(tm) Then
                msg = AllocCStringA("get length of")
                luaG_typeerror L, rb, msg
            End If
    End Select
    luaT_callTMres L, tm, rb, rb, ra
End Sub

'--- finish get/set (lvm.c:289-370) --------------------------------------------

' lvm.c:289  void luaV_finishget (...)
Public Sub luaV_finishget(ByVal L As Long, ByVal t As Long, ByVal key As Long, _
                          ByVal val As Long, ByVal slot As Long)
    Dim loop_ As Long
    Dim tm As Long
    Dim slot2 As Long
    Dim msg As Long

    protectTop L
    For loop_ = 1 To MAXTAGLOOP
        If slot = 0 Then
            tm = luaT_gettmbyobj(L, t, TM_INDEX)
            If ttisnil(tm) Then
                msg = AllocCStringA("index")
                luaG_typeerror L, t, msg
            End If
        Else
            tm = fasttm(L, MemGetLong(hvalue(t) + TB_METATABLE), TM_INDEX)
            If tm = 0 Then
                setnilvalue s2v(val)
                Exit Sub
            End If
        End If
        If ttisfunction(tm) Then
            luaT_callTMres L, tm, t, key, val
            Exit Sub
        End If
        t = tm
        If ttistable(t) Then
            slot2 = luaH_get(hvalue(t), key)
            If Not isempty(slot2) Then
                setobj2s L, val, slot2
                Exit Sub
            End If
        End If
        slot = 0
    Next loop_
    luaG_runerror L, "'__index' chain too long; possible loop"
End Sub

' lvm.c:332  void luaV_finishset (...)
Public Sub luaV_finishset(ByVal L As Long, ByVal t As Long, ByVal key As Long, _
                          ByVal val As Long, ByVal slot As Long)
    Dim loop_ As Long
    Dim tm As Long
    Dim h As Long
    Dim slot2 As Long
    Dim msg As Long
    Dim top As Long

    protectTop L
    For loop_ = 1 To MAXTAGLOOP
        If slot <> 0 Then
            h = hvalue(t)
            tm = fasttm(L, MemGetLong(h + TB_METATABLE), TM_NEWINDEX)
            If tm = 0 Then
                top = MemGetLong(L + LS_TOP)
                sethvalue L, top, h                 ' anchor 't'
                MemPutLong L + LS_TOP, top + SV_SIZE
                luaH_finishset L, h, key, slot, val
                MemPutLong L + LS_TOP, top
                invalidateTMcache h
                luaC_barrierback L, h, val
                Exit Sub
            End If
        Else
            tm = luaT_gettmbyobj(L, t, TM_NEWINDEX)
            If ttisnil(tm) Then
                msg = AllocCStringA("index")
                luaG_typeerror L, t, msg
            End If
        End If
        If ttisfunction(tm) Then
            luaT_callTM L, tm, t, key, val
            Exit Sub
        End If
        t = tm
        If ttistable(t) Then
            slot2 = luaH_get(hvalue(t), key)
            If Not isempty(slot2) Then
                setobj2t L, slot2, val
                luaC_barrierback L, hvalue(t), val
                Exit Sub
            End If
        End If
        slot = 0
    Next loop_
    luaG_runerror L, "'__newindex' chain too long; possible loop"
End Sub

'--- closures / for loops ------------------------------------------------------

' lvm.c:797  static void pushclosure (...)
Public Sub pushclosure(ByVal L As Long, ByVal p As Long, ByVal encup As Long, _
                       ByVal base As Long, ByVal ra As Long)
    Dim nup As Long
    Dim uv As Long
    Dim i As Long
    Dim ncl As Long
    Dim instack As Long
    Dim idx As Long

    nup = MemGetLong(p + P_SIZEUPVALUES)
    uv = MemGetLong(p + P_UPVALUES)
    ncl = luaF_newLclosure(L, nup)
    MemPutLong ncl + LC_P, p
    setclLvalue2s L, ra, ncl
    For i = 0 To nup - 1
        instack = MemGetByte(uv + i * UVD_SIZE + UVD_INSTACK)
        idx = MemGetByte(uv + i * UVD_SIZE + UVD_IDX)
        If instack <> 0 Then
            MemPutLong ncl + LC_UPVALS + i * 4, luaF_findupval(L, base + idx * SV_SIZE)
        Else
            MemPutLong ncl + LC_UPVALS + i * 4, MemGetLong(encup + idx * 4)
        End If
        luaC_objbarrier L, ncl, MemGetLong(ncl + LC_UPVALS + i * 4)
    Next i
End Sub

' lvm.c:178  static int forlimit (...)
Private Function forlimit(ByVal L As Long, ByVal init As Currency, ByVal lim As Long, _
                          ByRef p As Currency, ByVal step As Currency) As Boolean
    Dim flim As Double
    If Not luaV_tointeger64(lim, p, IIf(I64IsNeg(step), F2Iceil, F2Ifloor)) Then
        If Not tonumber(lim, flim) Then
            Dim whatp As Long
            whatp = AllocCStringA("limit")
            luaG_forerror L, lim, whatp
        End If
        If flim > 0# Then
            If I64IsNeg(step) Then
                forlimit = True
                Exit Function
            End If
            p = LUA_MAXINTEGER64()
        Else
            If I64Cmp(step, I64Zero()) > 0 Then
                forlimit = True
                Exit Function
            End If
            p = LUA_MININTEGER64()
        End If
    End If
    If I64Cmp(step, I64Zero()) > 0 Then
        forlimit = (I64Cmp(init, p) > 0)
    Else
        forlimit = (I64Cmp(init, p) < 0)
    End If
End Function

' lvm.c:208  static int forprep (lua_State *L, StkId ra)
Private Function forprep(ByVal L As Long, ByVal ra As Long) As Boolean
    Dim pinit As Long
    Dim plimit As Long
    Dim pstep As Long
    Dim init As Currency
    Dim stepv As Currency
    Dim limit As Currency
    Dim count As Currency
    Dim remnd As Currency
    Dim divisor As Currency
    Dim flim As Double
    Dim fstep As Double
    Dim finit As Double

    pinit = s2v(ra)
    plimit = s2v(ra + SV_SIZE)
    pstep = s2v(ra + 2 * SV_SIZE)
    If ttisinteger(pinit) And ttisinteger(pstep) Then
        init = ivalue64(pinit)
        stepv = ivalue64(pstep)
        If I64IsZero(stepv) Then luaG_runerror L, "'for' step is zero"
        setivalue64 s2v(ra + 3 * SV_SIZE), init
        If forlimit(L, init, plimit, limit, stepv) Then
            forprep = True
            Exit Function
        Else
            If I64Cmp(stepv, I64Zero()) > 0 Then
                count = I64Sub(limit, init)
                If Not I64Eq(stepv, I64One()) Then
                    I64UDivMod count, stepv, count, remnd
                End If
            Else
                count = I64Sub(init, limit)
                divisor = I64Add(I64Neg(I64Add(stepv, I64One())), I64One())
                I64UDivMod count, divisor, count, remnd
            End If
            setivalue64 plimit, count
        End If
    Else
        If Not tonumber(plimit, flim) Then
            Dim wl As Long
            wl = AllocCStringA("limit")
            luaG_forerror L, plimit, wl
        End If
        If Not tonumber(pstep, fstep) Then
            Dim ws As Long
            ws = AllocCStringA("step")
            luaG_forerror L, pstep, ws
        End If
        If Not tonumber(pinit, finit) Then
            Dim wi As Long
            wi = AllocCStringA("initial value")
            luaG_forerror L, pinit, wi
        End If
        If fstep = 0# Then luaG_runerror L, "'for' step is zero"
        If IIf(fstep > 0#, flim < finit, finit < flim) Then
            forprep = True
            Exit Function
        Else
            setfltvalue plimit, flim
            setfltvalue pstep, fstep
            setfltvalue s2v(ra), finit
            setfltvalue s2v(ra + 3 * SV_SIZE), finit
        End If
    End If
End Function

' lvm.c:268  static int floatforloop (StkId ra)
Private Function floatforloop(ByVal L As Long, ByVal ra As Long) As Boolean
    Dim stepv As Double
    Dim limit As Double
    Dim idx As Double

    stepv = fltvalue(s2v(ra + 2 * SV_SIZE))
    limit = fltvalue(s2v(ra + SV_SIZE))
    idx = fltvalue(s2v(ra))
    idx = l_add(idx, stepv)
    If IIf(stepv > 0#, idx <= limit, limit <= idx) Then
        chgfltvalue s2v(ra), idx
        setfltvalue s2v(ra + 3 * SV_SIZE), idx
        floatforloop = True
    End If
End Function

'--- interpreter helpers -------------------------------------------------------

' Integer operation for ao in 0..11 (add,sub,mul,mod,pow,div,idiv,band,bor,bxor,shl,shr)
Private Function intOp2(ByVal op As Long, ByVal a As Currency, ByVal b As Currency) As Currency
    Select Case op
        Case 0
            intOp2 = I64Add(a, b)
        Case 1
            intOp2 = I64Sub(a, b)
        Case 2
            intOp2 = I64Mul(a, b)
        Case 7
            intOp2 = I64And(a, b)
        Case 8
            intOp2 = I64Or(a, b)
        Case 9
            intOp2 = I64Xor(a, b)
        Case 10
            intOp2 = luaV_shiftl64(a, b)
        Case 11
            intOp2 = luaV_shiftr64(a, b)
        Case Else
            intOp2 = I64Zero()
    End Select
End Function

' luai_numadd/numsub/nummul/numdiv/numidiv: C evaluates them as IEEE-754
' operations, so 1/0 is inf and 0/0 is nan. VB6's native operators raise
' error 11 (division by zero) or error 6 (overflow) instead, which would
' abort the chunk; use the C-faithful helpers from mCRT.
Private Function floatOp2(ByVal op As Long, ByVal a As Double, ByVal b As Double) As Double
    Select Case op
        Case 0
            floatOp2 = l_add(a, b)
        Case 1
            floatOp2 = l_sub(a, b)
        Case 2
            floatOp2 = l_mul(a, b)
        Case 3
            floatOp2 = luaV_modf(0, a, b)
        Case 4
            floatOp2 = l_pow(a, b)
        Case 5
            floatOp2 = l_div(a, b)
        Case 6
            floatOp2 = l_floor(l_div(a, b))
        Case Else
            floatOp2 = 0#
    End Select
End Function

' Arithmetic with two registers/key operands.
Private Sub execArith(ByVal L As Long, ByVal ra As Long, ByVal v1 As Long, _
                      ByVal v2 As Long, ByVal ao As Long, ByRef pc As Long)
    Dim i1 As Currency
    Dim i2 As Currency
    Dim n1 As Double
    Dim n2 As Double

    If ao <= 2 Then
        If ttisinteger(v1) And ttisinteger(v2) Then
            setivalue64 s2v(ra), intOp2(ao, ivalue64(v1), ivalue64(v2))
            pc = pc + 1
            Exit Sub
        End If
    ElseIf ao = 3 Or ao = 6 Then
        If ttisinteger(v1) And ttisinteger(v2) Then
            If ao = 3 Then
                setivalue64 s2v(ra), luaV_mod64(L, ivalue64(v1), ivalue64(v2))
            Else
                setivalue64 s2v(ra), luaV_idiv64(L, ivalue64(v1), ivalue64(v2))
            End If
            pc = pc + 1
            Exit Sub
        End If
    ElseIf ao >= 7 Then
        If tointegerns64(v1, i1) Then
            If tointegerns64(v2, i2) Then
                setivalue64 s2v(ra), intOp2(ao, i1, i2)
                pc = pc + 1
            End If
        End If
        Exit Sub
    End If
    If tonumberns(v1, n1) Then
        If tonumberns(v2, n2) Then
            setfltvalue s2v(ra), floatOp2(ao, n1, n2)
            pc = pc + 1
        End If
    End If
End Sub

' Arithmetic with an immediate integer (OP_ADDI).
Private Sub execArithI(ByVal L As Long, ByVal ra As Long, ByVal v1 As Long, _
                       ByVal imm As Long, ByRef pc As Long)
    If ttisinteger(v1) Then
        setivalue64 s2v(ra), I64Add(ivalue64(v1), I64FromLong(imm))
        pc = pc + 1
    ElseIf ttisfloat(v1) Then
        setfltvalue s2v(ra), l_add(fltvalue(v1), CDbl(imm))
        pc = pc + 1
    End If
End Sub

' Order comparison with two registers: returns -1 if metamethod is needed.
Private Function execOrderReg(ByVal L As Long, ByVal ra As Long, ByVal rb As Long, _
                              ByVal mode As Long) As Long
    Dim ia As Currency
    Dim ib As Currency
    Dim n1 As Double
    Dim n2 As Double
    Dim cond As Boolean

    If ttisinteger(s2v(ra)) And ttisinteger(rb) Then
        ia = ivalue64(s2v(ra))
        ib = ivalue64(rb)
        If mode = 0 Then cond = (I64Cmp(ia, ib) < 0) Else cond = (I64Cmp(ia, ib) <= 0)
    ElseIf ttisnumber(s2v(ra)) And ttisnumber(rb) Then
        If mode = 0 Then cond = LTnum(s2v(ra), rb) Else cond = LEnum(s2v(ra), rb)
    Else
        execOrderReg = -1
        Exit Function
    End If
    If cond Then execOrderReg = 1 Else execOrderReg = 0
End Function

' Order comparison with an immediate operand (mode 0=lt, 1=le).
Private Function execOrderI(ByVal L As Long, ByVal ra As Long, ByVal im As Long, _
                            ByVal mode As Long, ByVal inv As Long, ByVal isf As Long, _
                            ByVal tm As Long) As Long
    Dim ia As Currency
    Dim imc As Currency
    Dim n1 As Double
    Dim fim As Double
    Dim cond As Boolean

    If ttisinteger(s2v(ra)) Then
        ia = ivalue64(s2v(ra))
        imc = I64FromLong(im)
        If inv <> 0 Then
            If mode = 0 Then cond = (I64Cmp(ia, imc) > 0) Else cond = (I64Cmp(ia, imc) >= 0)
        Else
            If mode = 0 Then cond = (I64Cmp(ia, imc) < 0) Else cond = (I64Cmp(ia, imc) <= 0)
        End If
    ElseIf ttisfloat(s2v(ra)) Then
        n1 = fltvalue(s2v(ra))
        fim = CDbl(im)
        If inv <> 0 Then
            If mode = 0 Then cond = l_lt(fim, n1) Else cond = l_le(fim, n1)
        Else
            If mode = 0 Then cond = l_lt(n1, fim) Else cond = l_le(n1, fim)
        End If
    Else
        cond = luaT_callorderiTM(L, s2v(ra), im, inv, isf, tm)
    End If
    If cond Then execOrderI = 1 Else execOrderI = 0
End Function

' docondjump: cond is 0/1, k is the expected condition.
Private Sub vCondJump(ByRef pc As Long, ByVal code As Long, ByVal cond As Long, _
                      ByVal k As Long)
    Dim ni As Long
    If (cond <> 0 And k = 0) Or (cond = 0 And k <> 0) Then
        pc = pc + 1
    Else
        ni = MemGetLong(code + pc * 4)
        pc = pc + GETARG_sJ(ni) + 1
    End If
End Sub

' lvm.c:818  void luaV_finishOp (lua_State *L)
Public Sub luaV_finishOp(ByVal L As Long)
    Dim ci As Long
    Dim base As Long
    Dim pc As Long
    Dim code As Long
    Dim inst As Long
    Dim op As Long
    Dim ra As Long
    Dim top As Long
    Dim a As Long
    Dim total As Long
    Dim res As Long
    Dim cond As Long

    ci = MemGetLong(L + LS_CI)
    base = MemGetLong(ci + CI_FUNC) + SV_SIZE
    pc = MemGetLong(ci + CI_U_L_SAVEDPC)
    inst = MemGetLong(pc - 4)                    ' interrupted instruction
    op = GET_OPCODE(inst)
    code = pc
    Select Case op
        Case OP_MMBIN, OP_MMBINI, OP_MMBINK
            res = base + GETARG_A(MemGetLong(code - 8)) * SV_SIZE
            MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) - SV_SIZE
            setobjs2s L, res, MemGetLong(L + LS_TOP)
        Case OP_UNM, OP_BNOT, OP_LEN, OP_GETTABUP, OP_GETTABLE, OP_GETI, _
             OP_GETFIELD, OP_SELF
            ra = base + GETARG_A(inst) * SV_SIZE
            MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) - SV_SIZE
            setobjs2s L, ra, MemGetLong(L + LS_TOP)
        Case OP_LT, OP_LE, OP_LTI, OP_LEI, OP_GTI, OP_GEI, OP_EQ
            top = MemGetLong(L + LS_TOP)
            If l_isfalse(s2v(top - SV_SIZE)) Then cond = 0 Else cond = 1
            MemPutLong L + LS_TOP, top - SV_SIZE
            If cond <> GETARG_k(inst) Then
                MemPutLong ci + CI_U_L_SAVEDPC, pc + 4  ' skip jump instruction
            Else
                MemPutLong ci + CI_U_L_SAVEDPC, pc      ' execute jump next
            End If
        Case OP_CONCAT
            top = MemGetLong(L + LS_TOP) - SV_SIZE
            a = GETARG_A(inst)
            total = (top - SV_SIZE - (base + a * SV_SIZE)) \ SV_SIZE
            setobjs2s L, top - 2 * SV_SIZE, top
            MemPutLong L + LS_TOP, top - SV_SIZE
            luaV_concat L, total
        Case OP_CLOSE
            MemPutLong ci + CI_U_L_SAVEDPC, pc - 4
        Case OP_RETURN
            ra = base + GETARG_A(inst) * SV_SIZE
            MemPutLong L + LS_TOP, ra + MemGetShort(ci + CI_U2_NRES) * SV_SIZE
            MemPutLong ci + CI_U_L_SAVEDPC, pc - 4
    End Select
End Sub

' lvm.c:1155  void luaV_execute (lua_State *L, CallInfo *ci)
Public Sub luaV_execute(ByVal L As Long, ByVal ci As Long)
    Dim cl As Long
    Dim pr As Long
    Dim k As Long
    Dim code As Long
    Dim base As Long
    Dim pc As Long
    Dim i As Long
    Dim op As Long
    Dim ra As Long
    Dim v1 As Long
    Dim v2 As Long
    Dim slot As Long
    Dim t As Long
    Dim h As Long
    Dim n As Long
    Dim b As Long
    Dim c As Long
    Dim extra As Long
    Dim cond As Long
    Dim im As Long
    Dim isf As Long
    Dim inv As Long
    Dim tm As Long
    Dim newci As Long
    Dim delta As Long
    Dim nparams1 As Long
    Dim last As Long
    Dim pi As Long
    Dim result As Long
    Dim p As Long
    Dim uv As Long
    Dim upval As Long
    Dim key(0 To TV_SIZE - 1) As Byte
    Dim count As Long
    Dim stepv As Long
    Dim idx As Long
    Dim idx64 As Currency
    Dim count64 As Currency
    Dim step64 As Currency
    Dim mode As Long
    Dim ao As Long
    Dim trap As Long

    pr = MemGetLong(clLvalue(s2v(MemGetLong(ci + CI_FUNC))) + LC_P)
    cl = clLvalue(s2v(MemGetLong(ci + CI_FUNC)))
    k = MemGetLong(pr + P_K)
    code = MemGetLong(pr + P_CODE)
    pc = (MemGetLong(ci + CI_U_L_SAVEDPC) - code) \ 4

    trap = MemGetByte(L + LS_HOOKMASK)
    If trap <> 0 Then trap = luaG_tracecall(L)

    Do
        If trap <> 0 Then
            trap = luaG_traceexec(L, code + pc * 4)
        End If
        base = MemGetLong(ci + CI_FUNC) + SV_SIZE
        i = MemGetLong(code + pc * 4)
        pc = pc + 1
        MemPutLong ci + CI_U_L_SAVEDPC, code + pc * 4
        op = GET_OPCODE(i)
        Select Case op
            Case OP_MOVE
                ra = base + GETARG_A(i) * SV_SIZE
                setobjs2s L, ra, base + GETARG_B(i) * SV_SIZE
            Case OP_LOADI
                ra = base + GETARG_A(i) * SV_SIZE
                setivalue64 s2v(ra), I64FromLong(GETARG_sBx(i))
            Case OP_LOADF
                ra = base + GETARG_A(i) * SV_SIZE
                setfltvalue s2v(ra), CDbl(GETARG_sBx(i))
            Case OP_LOADK
                ra = base + GETARG_A(i) * SV_SIZE
                setobj2s L, ra, k + GETARG_Bx(i) * TV_SIZE
            Case OP_LOADKX
                ra = base + GETARG_A(i) * SV_SIZE
                setobj2s L, ra, k + GETARG_Ax(MemGetLong(code + pc * 4)) * TV_SIZE
                pc = pc + 1
            Case OP_LOADFALSE
                setbfvalue s2v(base + GETARG_A(i) * SV_SIZE)
            Case OP_LFALSESKIP
                setbfvalue s2v(base + GETARG_A(i) * SV_SIZE)
                pc = pc + 1
            Case OP_LOADTRUE
                setbtvalue s2v(base + GETARG_A(i) * SV_SIZE)
            Case OP_LOADNIL
                ra = base + GETARG_A(i) * SV_SIZE
                b = GETARG_B(i)
                Do
                    setnilvalue s2v(ra)
                    ra = ra + SV_SIZE
                    b = b - 1
                Loop While b >= 0
            Case OP_GETUPVAL
                ra = base + GETARG_A(i) * SV_SIZE
                uv = MemGetLong(cl + LC_UPVALS + GETARG_B(i) * 4)
                setobj2s L, ra, MemGetLong(uv + UV_V)
            Case OP_SETUPVAL
                ra = base + GETARG_A(i) * SV_SIZE
                uv = MemGetLong(cl + LC_UPVALS + GETARG_B(i) * 4)
                setobj L, MemGetLong(uv + UV_V), s2v(ra)
            Case OP_GETTABUP
                ra = base + GETARG_A(i) * SV_SIZE
                uv = MemGetLong(cl + LC_UPVALS + GETARG_B(i) * 4)
                upval = MemGetLong(uv + UV_V)
                v2 = k + GETARG_C(i) * TV_SIZE
                slot = 0
                If ttistable(upval) Then
                    slot = luaH_getshortstr(hvalue(upval), tsvalue(v2))
                End If
                If slotHasValue(slot) Then
                    setobj2s L, ra, slot
                Else
                    luaV_finishget L, upval, v2, ra, slot
                End If
            Case OP_GETTABLE
                ra = base + GETARG_A(i) * SV_SIZE
                v1 = s2v(base + GETARG_B(i) * SV_SIZE)
                v2 = s2v(base + GETARG_C(i) * SV_SIZE)
                slot = 0
                If ttistable(v1) Then
                    If ttisinteger(v2) Then
                        slot = luaH_getint64(hvalue(v1), ivalue64(v2))
                    Else
                        slot = luaH_get(hvalue(v1), v2)
                    End If
                End If
                If slotHasValue(slot) Then
                    setobj2s L, ra, slot
                Else
                    luaV_finishget L, v1, v2, ra, slot
                End If
            Case OP_GETI
                ra = base + GETARG_A(i) * SV_SIZE
                v1 = s2v(base + GETARG_B(i) * SV_SIZE)
                c = GETARG_C(i)
                slot = 0
                If ttistable(v1) Then slot = luaH_getint64(hvalue(v1), I64FromLong(c))
                If slotHasValue(slot) Then
                    setobj2s L, ra, slot
                Else
                    setivalue64 VarPtr(key(0)), I64FromLong(c)
                    luaV_finishget L, v1, VarPtr(key(0)), ra, slot
                End If
            Case OP_GETFIELD
                ra = base + GETARG_A(i) * SV_SIZE
                v1 = s2v(base + GETARG_B(i) * SV_SIZE)
                v2 = k + GETARG_C(i) * TV_SIZE
                slot = 0
                If ttistable(v1) Then
                    slot = luaH_getshortstr(hvalue(v1), tsvalue(v2))
                End If
                If slotHasValue(slot) Then
                    setobj2s L, ra, slot
                Else
                    luaV_finishget L, v1, v2, ra, slot
                End If
            Case OP_SETTABUP
                uv = MemGetLong(cl + LC_UPVALS + GETARG_A(i) * 4)
                upval = MemGetLong(uv + UV_V)
                v1 = k + GETARG_B(i) * TV_SIZE
                If TESTARG_k(i) <> 0 Then
                    v2 = k + GETARG_C(i) * TV_SIZE
                Else
                    v2 = s2v(base + GETARG_C(i) * SV_SIZE)
                End If
                slot = 0
                If ttistable(upval) Then
                    slot = luaH_getshortstr(hvalue(upval), tsvalue(v1))
                End If
                If slotHasValue(slot) Then
                    setobj2t L, slot, v2
                Else
                    luaV_finishset L, upval, v1, v2, slot
                End If
            Case OP_SETTABLE
                ra = base + GETARG_A(i) * SV_SIZE
                v1 = s2v(base + GETARG_B(i) * SV_SIZE)
                If TESTARG_k(i) <> 0 Then
                    v2 = k + GETARG_C(i) * TV_SIZE
                Else
                    v2 = s2v(base + GETARG_C(i) * SV_SIZE)
                End If
                slot = 0
                If ttistable(s2v(ra)) Then
                    If ttisinteger(v1) Then
                        slot = luaH_getint64(hvalue(s2v(ra)), ivalue64(v1))
                    Else
                        slot = luaH_get(hvalue(s2v(ra)), v1)
                    End If
                End If
                If slotHasValue(slot) Then
                    setobj2t L, slot, v2
                Else
                    luaV_finishset L, s2v(ra), v1, v2, slot
                End If
            Case OP_SETI
                ra = base + GETARG_A(i) * SV_SIZE
                c = GETARG_B(i)
                If TESTARG_k(i) <> 0 Then
                    v2 = k + GETARG_C(i) * TV_SIZE
                Else
                    v2 = s2v(base + GETARG_C(i) * SV_SIZE)
                End If
                slot = 0
                If ttistable(s2v(ra)) Then slot = luaH_getint64(hvalue(s2v(ra)), I64FromLong(c))
                If slotHasValue(slot) Then
                    setobj2t L, slot, v2
                Else
                    setivalue64 VarPtr(key(0)), I64FromLong(c)
                    luaV_finishset L, s2v(ra), VarPtr(key(0)), v2, slot
                End If
            Case OP_SETFIELD
                ra = base + GETARG_A(i) * SV_SIZE
                v1 = k + GETARG_B(i) * TV_SIZE
                If TESTARG_k(i) <> 0 Then
                    v2 = k + GETARG_C(i) * TV_SIZE
                Else
                    v2 = s2v(base + GETARG_C(i) * SV_SIZE)
                End If
                slot = 0
                If ttistable(s2v(ra)) Then
                    slot = luaH_getshortstr(hvalue(s2v(ra)), tsvalue(v1))
                End If
                If slotHasValue(slot) Then
                    setobj2t L, slot, v2
                Else
                    luaV_finishset L, s2v(ra), v1, v2, slot
                End If
            Case OP_NEWTABLE
                ra = base + GETARG_A(i) * SV_SIZE
                b = GETARG_B(i)
                c = GETARG_C(i)
                If b > 0 Then b = 2 ^ (b - 1)
                extra = GETARG_Ax(MemGetLong(code + pc * 4))
                If TESTARG_k(i) <> 0 Then c = c + extra * (MAXARG_C + 1)
                pc = pc + 1
                MemPutLong L + LS_TOP, ra + SV_SIZE
                t = luaH_new(L)
                sethvalue2s L, ra, t
                If b <> 0 Or c <> 0 Then luaH_resize L, t, c, b
                luaC_checkGCTop L, ra + SV_SIZE
            Case OP_SELF
                ra = base + GETARG_A(i) * SV_SIZE
                v1 = s2v(base + GETARG_B(i) * SV_SIZE)
                If TESTARG_k(i) <> 0 Then
                    v2 = k + GETARG_C(i) * TV_SIZE
                Else
                    v2 = s2v(base + GETARG_C(i) * SV_SIZE)
                End If
                setobj2s L, ra + SV_SIZE, v1
                slot = 0
                If ttistable(v1) Then
                    slot = luaH_getstr(hvalue(v1), tsvalue(v2))
                End If
                If slotHasValue(slot) Then
                    setobj2s L, ra, slot
                Else
                    luaV_finishget L, v1, v2, ra, slot
                End If
            Case OP_ADDI
                ra = base + GETARG_A(i) * SV_SIZE
                execArithI L, ra, s2v(base + GETARG_B(i) * SV_SIZE), _
                           GETARG_sC(i), pc
            Case OP_ADDK
                ra = base + GETARG_A(i) * SV_SIZE
                execArith L, ra, s2v(base + GETARG_B(i) * SV_SIZE), _
                          k + GETARG_C(i) * TV_SIZE, 0, pc
            Case OP_SUBK
                ra = base + GETARG_A(i) * SV_SIZE
                execArith L, ra, s2v(base + GETARG_B(i) * SV_SIZE), _
                          k + GETARG_C(i) * TV_SIZE, 1, pc
            Case OP_MULK
                ra = base + GETARG_A(i) * SV_SIZE
                execArith L, ra, s2v(base + GETARG_B(i) * SV_SIZE), _
                          k + GETARG_C(i) * TV_SIZE, 2, pc
            Case OP_MODK
                ra = base + GETARG_A(i) * SV_SIZE
                execArith L, ra, s2v(base + GETARG_B(i) * SV_SIZE), _
                          k + GETARG_C(i) * TV_SIZE, 3, pc
            Case OP_POWK
                ra = base + GETARG_A(i) * SV_SIZE
                execArith L, ra, s2v(base + GETARG_B(i) * SV_SIZE), _
                          k + GETARG_C(i) * TV_SIZE, 4, pc
            Case OP_DIVK
                ra = base + GETARG_A(i) * SV_SIZE
                execArith L, ra, s2v(base + GETARG_B(i) * SV_SIZE), _
                          k + GETARG_C(i) * TV_SIZE, 5, pc
            Case OP_IDIVK
                ra = base + GETARG_A(i) * SV_SIZE
                execArith L, ra, s2v(base + GETARG_B(i) * SV_SIZE), _
                          k + GETARG_C(i) * TV_SIZE, 6, pc
            Case OP_BANDK
                ra = base + GETARG_A(i) * SV_SIZE
                execArith L, ra, s2v(base + GETARG_B(i) * SV_SIZE), _
                          k + GETARG_C(i) * TV_SIZE, 7, pc
            Case OP_BORK
                ra = base + GETARG_A(i) * SV_SIZE
                execArith L, ra, s2v(base + GETARG_B(i) * SV_SIZE), _
                          k + GETARG_C(i) * TV_SIZE, 8, pc
            Case OP_BXORK
                ra = base + GETARG_A(i) * SV_SIZE
                execArith L, ra, s2v(base + GETARG_B(i) * SV_SIZE), _
                          k + GETARG_C(i) * TV_SIZE, 9, pc
            Case OP_SHRI
                ra = base + GETARG_A(i) * SV_SIZE
                v1 = s2v(base + GETARG_B(i) * SV_SIZE)
                If tointegerns64(v1, idx64) Then
                    setivalue64 s2v(ra), luaV_shiftl64(idx64, I64FromLong(NegW32(GETARG_sC(i))))
                    pc = pc + 1
                End If
            Case OP_SHLI
                ra = base + GETARG_A(i) * SV_SIZE
                v1 = s2v(base + GETARG_B(i) * SV_SIZE)
                If tointegerns64(v1, idx64) Then
                    setivalue64 s2v(ra), luaV_shiftl64(I64FromLong(GETARG_sC(i)), idx64)
                    pc = pc + 1
                End If
            Case OP_ADD
                ra = base + GETARG_A(i) * SV_SIZE
                execArith L, ra, s2v(base + GETARG_B(i) * SV_SIZE), _
                          s2v(base + GETARG_C(i) * SV_SIZE), 0, pc
            Case OP_SUB
                ra = base + GETARG_A(i) * SV_SIZE
                execArith L, ra, s2v(base + GETARG_B(i) * SV_SIZE), _
                          s2v(base + GETARG_C(i) * SV_SIZE), 1, pc
            Case OP_MUL
                ra = base + GETARG_A(i) * SV_SIZE
                execArith L, ra, s2v(base + GETARG_B(i) * SV_SIZE), _
                          s2v(base + GETARG_C(i) * SV_SIZE), 2, pc
            Case OP_MOD
                ra = base + GETARG_A(i) * SV_SIZE
                execArith L, ra, s2v(base + GETARG_B(i) * SV_SIZE), _
                          s2v(base + GETARG_C(i) * SV_SIZE), 3, pc
            Case OP_POW
                ra = base + GETARG_A(i) * SV_SIZE
                execArith L, ra, s2v(base + GETARG_B(i) * SV_SIZE), _
                          s2v(base + GETARG_C(i) * SV_SIZE), 4, pc
            Case OP_DIV
                ra = base + GETARG_A(i) * SV_SIZE
                execArith L, ra, s2v(base + GETARG_B(i) * SV_SIZE), _
                          s2v(base + GETARG_C(i) * SV_SIZE), 5, pc
            Case OP_IDIV
                ra = base + GETARG_A(i) * SV_SIZE
                execArith L, ra, s2v(base + GETARG_B(i) * SV_SIZE), _
                          s2v(base + GETARG_C(i) * SV_SIZE), 6, pc
            Case OP_BAND
                ra = base + GETARG_A(i) * SV_SIZE
                execArith L, ra, s2v(base + GETARG_B(i) * SV_SIZE), _
                          s2v(base + GETARG_C(i) * SV_SIZE), 7, pc
            Case OP_BOR
                ra = base + GETARG_A(i) * SV_SIZE
                execArith L, ra, s2v(base + GETARG_B(i) * SV_SIZE), _
                          s2v(base + GETARG_C(i) * SV_SIZE), 8, pc
            Case OP_BXOR
                ra = base + GETARG_A(i) * SV_SIZE
                execArith L, ra, s2v(base + GETARG_B(i) * SV_SIZE), _
                          s2v(base + GETARG_C(i) * SV_SIZE), 9, pc
            Case OP_SHR
                ra = base + GETARG_A(i) * SV_SIZE
                execArith L, ra, s2v(base + GETARG_B(i) * SV_SIZE), _
                          s2v(base + GETARG_C(i) * SV_SIZE), 11, pc
            Case OP_SHL
                ra = base + GETARG_A(i) * SV_SIZE
                execArith L, ra, s2v(base + GETARG_B(i) * SV_SIZE), _
                          s2v(base + GETARG_C(i) * SV_SIZE), 10, pc
            Case OP_MMBIN
                ra = base + GETARG_A(i) * SV_SIZE
                pi = MemGetLong(code + (pc - 2) * 4)
                result = base + GETARG_A(pi) * SV_SIZE
                luaT_trybinTM L, s2v(ra), s2v(base + GETARG_B(i) * SV_SIZE), _
                              result, GETARG_C(i)
            Case OP_MMBINI
                ra = base + GETARG_A(i) * SV_SIZE
                pi = MemGetLong(code + (pc - 2) * 4)
                result = base + GETARG_A(pi) * SV_SIZE
                luaT_trybiniTM L, s2v(ra), I64FromLong(GETARG_sB(i)), GETARG_k(i), result, _
                               GETARG_C(i)
            Case OP_MMBINK
                ra = base + GETARG_A(i) * SV_SIZE
                pi = MemGetLong(code + (pc - 2) * 4)
                result = base + GETARG_A(pi) * SV_SIZE
                luaT_trybinassocTM L, s2v(ra), k + GETARG_B(i) * TV_SIZE, _
                                   GETARG_k(i), result, GETARG_C(i)
            Case OP_UNM
                ra = base + GETARG_A(i) * SV_SIZE
                v1 = s2v(base + GETARG_B(i) * SV_SIZE)
                If ttisinteger(v1) Then
                    setivalue64 s2v(ra), I64Neg(ivalue64(v1))
                ElseIf ttisfloat(v1) Then
                    setfltvalue s2v(ra), l_unm(fltvalue(v1))
                Else
                    luaT_trybinTM L, v1, v1, ra, TM_UNM
                End If
            Case OP_BNOT
                ra = base + GETARG_A(i) * SV_SIZE
                v1 = s2v(base + GETARG_B(i) * SV_SIZE)
                If tointegerns64(v1, idx64) Then
                    setivalue64 s2v(ra), I64Not(idx64)
                Else
                    luaT_trybinTM L, v1, v1, ra, TM_BNOT
                End If
            Case OP_NOT
                ra = base + GETARG_A(i) * SV_SIZE
                v1 = s2v(base + GETARG_B(i) * SV_SIZE)
                If l_isfalse(v1) Then setbtvalue s2v(ra) Else setbfvalue s2v(ra)
            Case OP_LEN
                ra = base + GETARG_A(i) * SV_SIZE
                luaV_objlen L, ra, s2v(base + GETARG_B(i) * SV_SIZE)
            Case OP_CONCAT
                ra = base + GETARG_A(i) * SV_SIZE
                n = GETARG_B(i)
                MemPutLong L + LS_TOP, ra + n * SV_SIZE
                luaV_concat L, n
                luaC_checkGCTop L, MemGetLong(L + LS_TOP)
            Case OP_CLOSE
                ra = base + GETARG_A(i) * SV_SIZE
                luaF_close L, ra, LUA_OK, 1
            Case OP_TBC
                ra = base + GETARG_A(i) * SV_SIZE
                luaF_newtbcupval L, ra
            Case OP_JMP
                pc = pc + GETARG_sJ(i)
            Case OP_EQ
                ra = base + GETARG_A(i) * SV_SIZE
                cond = 0
                If luaV_equalobj(L, s2v(ra), s2v(base + GETARG_B(i) * SV_SIZE)) Then
                    cond = 1
                End If
                vCondJump pc, code, cond, GETARG_k(i)
            Case OP_LT
                ra = base + GETARG_A(i) * SV_SIZE
                cond = execOrderReg(L, ra, s2v(base + GETARG_B(i) * SV_SIZE), 0)
                If cond < 0 Then
                    If lessthanothers(L, s2v(ra), s2v(base + GETARG_B(i) * SV_SIZE)) Then
                        cond = 1
                    Else
                        cond = 0
                    End If
                End If
                vCondJump pc, code, cond, GETARG_k(i)
            Case OP_LE
                ra = base + GETARG_A(i) * SV_SIZE
                cond = execOrderReg(L, ra, s2v(base + GETARG_B(i) * SV_SIZE), 1)
                If cond < 0 Then
                    If lessequalothers(L, s2v(ra), s2v(base + GETARG_B(i) * SV_SIZE)) Then
                        cond = 1
                    Else
                        cond = 0
                    End If
                End If
                vCondJump pc, code, cond, GETARG_k(i)
            Case OP_EQK
                ra = base + GETARG_A(i) * SV_SIZE
                cond = 0
                If luaV_equalobj(0, s2v(ra), k + GETARG_B(i) * TV_SIZE) Then cond = 1
                vCondJump pc, code, cond, GETARG_k(i)
            Case OP_EQI
                ra = base + GETARG_A(i) * SV_SIZE
                im = GETARG_sB(i)
                cond = 0
                If ttisinteger(s2v(ra)) Then
                    If I64Eq(ivalue64(s2v(ra)), I64FromLong(im)) Then cond = 1
                ElseIf ttisfloat(s2v(ra)) Then
                    If fltvalue(s2v(ra)) = CDbl(im) Then cond = 1
                End If
                vCondJump pc, code, cond, GETARG_k(i)
            Case OP_LTI
                ra = base + GETARG_A(i) * SV_SIZE
                cond = execOrderI(L, ra, GETARG_sB(i), 0, 0, GETARG_C(i), TM_LT)
                vCondJump pc, code, cond, GETARG_k(i)
            Case OP_LEI
                ra = base + GETARG_A(i) * SV_SIZE
                cond = execOrderI(L, ra, GETARG_sB(i), 1, 0, GETARG_C(i), TM_LE)
                vCondJump pc, code, cond, GETARG_k(i)
            Case OP_GTI
                ra = base + GETARG_A(i) * SV_SIZE
                cond = execOrderI(L, ra, GETARG_sB(i), 0, 1, GETARG_C(i), TM_LT)
                vCondJump pc, code, cond, GETARG_k(i)
            Case OP_GEI
                ra = base + GETARG_A(i) * SV_SIZE
                cond = execOrderI(L, ra, GETARG_sB(i), 1, 1, GETARG_C(i), TM_LE)
                vCondJump pc, code, cond, GETARG_k(i)
            Case OP_TEST
                ra = base + GETARG_A(i) * SV_SIZE
                If l_isfalse(s2v(ra)) Then cond = 0 Else cond = 1
                vCondJump pc, code, cond, GETARG_k(i)
            Case OP_TESTSET
                ra = base + GETARG_A(i) * SV_SIZE
                v1 = s2v(base + GETARG_B(i) * SV_SIZE)
                If l_isfalse(v1) = (GETARG_k(i) <> 0) Then
                    pc = pc + 1
                Else
                    setobj2s L, ra, v1
                    pi = MemGetLong(code + pc * 4)
                    pc = pc + GETARG_sJ(pi) + 1
                End If
            Case OP_CALL
                ra = base + GETARG_A(i) * SV_SIZE
                b = GETARG_B(i)
                If b <> 0 Then MemPutLong L + LS_TOP, ra + b * SV_SIZE
                MemPutLong ci + CI_U_L_SAVEDPC, code + pc * 4
                newci = luaD_precall(L, ra, GETARG_C(i) - 1)
                If newci <> 0 Then luaV_execute L, newci
            Case OP_TAILCALL
                ra = base + GETARG_A(i) * SV_SIZE
                b = GETARG_B(i)
                nparams1 = GETARG_C(i)
                delta = 0
                If nparams1 <> 0 Then
                    delta = MemGetLong(ci + CI_U_L_NEXTRARGS) + nparams1
                End If
                If b <> 0 Then
                    MemPutLong L + LS_TOP, ra + b * SV_SIZE
                Else
                    b = (MemGetLong(L + LS_TOP) - ra) \ SV_SIZE
                End If
                MemPutLong ci + CI_U_L_SAVEDPC, code + pc * 4
                If TESTARG_k(i) <> 0 Then luaF_closeupval L, base
                n = luaD_pretailcall(L, ci, ra, b, delta)
                If n < 0 Then
                    luaV_execute L, ci
                Else
                    MemPutLong ci + CI_FUNC, MemGetLong(ci + CI_FUNC) - delta * SV_SIZE
                    luaD_poscall L, ci, n
                End If
                Exit Sub
            Case OP_RETURN
                ra = base + GETARG_A(i) * SV_SIZE
                n = GETARG_B(i) - 1
                nparams1 = GETARG_C(i)
                If n < 0 Then n = (MemGetLong(L + LS_TOP) - ra) \ SV_SIZE
                MemPutLong ci + CI_U_L_SAVEDPC, code + pc * 4
                If TESTARG_k(i) <> 0 Then
                    MemPutShort ci + CI_U2_NRES, n
                    If MemGetLong(L + LS_TOP) < MemGetLong(ci + CI_TOP) Then
                        MemPutLong L + LS_TOP, MemGetLong(ci + CI_TOP)
                    End If
                    luaF_close L, base, CLOSEKTOP, 1
                    base = MemGetLong(ci + CI_FUNC) + SV_SIZE
                    ra = base + GETARG_A(i) * SV_SIZE
                End If
                If nparams1 <> 0 Then
                    MemPutLong ci + CI_FUNC, MemGetLong(ci + CI_FUNC) - _
                               (MemGetLong(ci + CI_U_L_NEXTRARGS) + nparams1) * SV_SIZE
                End If
                MemPutLong L + LS_TOP, ra + n * SV_SIZE
                luaD_poscall L, ci, n
                Exit Sub
            Case OP_RETURN0
                luaD_poscall L, ci, 0
                Exit Sub
            Case OP_RETURN1
                ra = base + GETARG_A(i) * SV_SIZE
                MemPutLong L + LS_TOP, ra + SV_SIZE
                luaD_poscall L, ci, 1
                Exit Sub
            Case OP_FORLOOP
                ra = base + GETARG_A(i) * SV_SIZE
                b = GETARG_Bx(i)
                If ttisinteger(s2v(ra + 2 * SV_SIZE)) Then
                    count64 = ivalue64(s2v(ra + SV_SIZE))
                    If Not I64IsZero(count64) Then
                        step64 = ivalue64(s2v(ra + 2 * SV_SIZE))
                        idx64 = ivalue64(s2v(ra))
                        setivalue64 s2v(ra + SV_SIZE), I64Sub(count64, I64One())
                        idx64 = I64Add(idx64, step64)
                        setivalue64 s2v(ra), idx64
                        setivalue64 s2v(ra + 3 * SV_SIZE), idx64
                        pc = pc - b
                    End If
                ElseIf floatforloop(L, ra) Then
                        pc = pc - b
                End If
            Case OP_FORPREP
                ra = base + GETARG_A(i) * SV_SIZE
                b = GETARG_Bx(i)
                If forprep(L, ra) Then pc = pc + b + 1
            Case OP_TFORPREP
                ra = base + GETARG_A(i) * SV_SIZE
                b = GETARG_Bx(i)
                luaF_newtbcupval L, ra + 3 * SV_SIZE
                pc = pc + b
            Case OP_TFORCALL
                ra = base + GETARG_A(i) * SV_SIZE
                MemCopy ra + 4 * SV_SIZE, ra, 3 * SV_SIZE
                MemPutLong L + LS_TOP, ra + 7 * SV_SIZE
                luaD_call L, ra + 4 * SV_SIZE, GETARG_C(i)
            Case OP_TFORLOOP
                ra = base + GETARG_A(i) * SV_SIZE
                b = GETARG_Bx(i)
                If Not ttisnil(s2v(ra + 4 * SV_SIZE)) Then
                    setobjs2s L, ra + 2 * SV_SIZE, ra + 4 * SV_SIZE
                        pc = pc - b
                End If
            Case OP_SETLIST
                ra = base + GETARG_A(i) * SV_SIZE
                n = GETARG_B(i)
                last = GETARG_C(i)
                h = hvalue(s2v(ra))
                If n = 0 Then
                    n = (MemGetLong(L + LS_TOP) - ra) \ SV_SIZE - 1
                Else
                    MemPutLong L + LS_TOP, MemGetLong(ci + CI_TOP)
                End If
                last = last + n
                If TESTARG_k(i) <> 0 Then
                    last = last + GETARG_Ax(MemGetLong(code + pc * 4)) * (MAXARG_C + 1)
                    pc = pc + 1
                End If
                If U32Cmp(last, luaH_realasize(h)) > 0 Then
                    luaH_resizearray L, h, last
                End If
                Do While n > 0
                    setobj2t L, MemGetLong(h + TB_ARRAY) + (last - 1) * SV_SIZE, _
                               s2v(ra + n * SV_SIZE)
                    last = last - 1
                    n = n - 1
                Loop
            Case OP_CLOSURE
                ra = base + GETARG_A(i) * SV_SIZE
                p = MemGetLong(MemGetLong(pr + P_P) + GETARG_Bx(i) * 4)
                pushclosure L, p, cl + LC_UPVALS, base, ra
                luaC_checkGCTop L, ra + SV_SIZE
            Case OP_VARARG
                ra = base + GETARG_A(i) * SV_SIZE
                luaT_getvarargs L, ci, ra, GETARG_C(i) - 1
            Case OP_VARARGPREP
                luaT_adjustvarargs L, GETARG_A(i), ci, pr
                trap = MemGetByte(ci + CI_U_L_TRAP)
                If trap <> 0 Then
                    luaD_hookcall L, ci
                    MemPutLong L + LS_OLDPC, 1
                End If
            Case OP_EXTRAARG
                ' no-op; consumed by the preceding instruction
        End Select
        trap = MemGetByte(ci + CI_U_L_TRAP)
    Loop
End Sub
