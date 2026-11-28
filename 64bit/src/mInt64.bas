Attribute VB_Name = "mInt64"
'===============================================================================
' Lua 5.4.8 -> VB6 port - 64-bit integer helpers (64-bit profile)
'
' lua_Integer is a 64-bit signed integer. VB6 has no native 64-bit integer, so
' this module uses Currency as a raw 64-bit carrier:
'
'   raw bits = MemGetLong(VarPtr(v))       (low 32 bits)
'              MemGetLong(VarPtr(v) + 4)   (high 32 bits)
'
' The numeric value of the Currency (raw / 10000) is irrelevant here. Never
' use Currency arithmetic for 64-bit values except comparisons: VB6 raises
' overflow on add/sub overflow and multiply/divide/mod operate on the scaled
' value. Every operation below works on the two halves and never raises.
'
' Conventions:
'   * "U" routines treat the bit pattern as unsigned (lua_Unsigned).
'   * Div/Mod follow C truncation toward zero; Lua's floor adjustments are
'     applied by the callers in mVM (luaV_idiv / luaV_mod), like lvm.c.
'===============================================================================
Option Explicit

'--- raw access ----------------------------------------------------------------

Public Function I64Lo(ByVal v As Currency) As Long
    I64Lo = MemGetLong(VarPtr(v))
End Function

Public Function I64Hi(ByVal v As Currency) As Long
    I64Hi = MemGetLong(VarPtr(v) + 4)
End Function

Public Function I64From(ByVal lo As Long, ByVal hi As Long) As Currency
    Dim v As Currency
    MemPutLong VarPtr(v), lo
    MemPutLong VarPtr(v) + 4, hi
    I64From = v
End Function

' Store the raw 64-bit value at an arbitrary memory address.
Public Sub I64Store(ByVal p As Long, ByVal v As Currency)
    MemPutLong p, I64Lo(v)
    MemPutLong p + 4, I64Hi(v)
End Sub

Public Function I64FromLong(ByVal v As Long) As Currency
    If v < 0 Then
        I64FromLong = I64From(v, -1)
    Else
        I64FromLong = I64From(v, 0)
    End If
End Function

Public Function I64Zero() As Currency
    I64Zero = I64From(0, 0)
End Function

Public Function I64One() As Currency
    I64One = I64From(1, 0)
End Function

Public Function I64MinusOne() As Currency
    I64MinusOne = I64From(-1, -1)
End Function

Public Function I64Max() As Currency
    I64Max = I64From(-1, &H7FFFFFFF)
End Function

Public Function I64Min() As Currency
    I64Min = I64From(0, &H80000000)
End Function

'--- predicates -----------------------------------------------------------------

Public Function I64IsNeg(ByVal v As Currency) As Boolean
    I64IsNeg = (I64Hi(v) < 0)
End Function

Public Function I64IsZero(ByVal v As Currency) As Boolean
    I64IsZero = (I64Lo(v) = 0 And I64Hi(v) = 0)
End Function

Public Function I64Eq(ByVal a As Currency, ByVal b As Currency) As Boolean
    I64Eq = (I64Lo(a) = I64Lo(b) And I64Hi(a) = I64Hi(b))
End Function

' Signed comparison. Currency compares the raw-scaled values, which preserves
' signed 64-bit ordering exactly (the scale is a common positive factor).
Public Function I64Cmp(ByVal a As Currency, ByVal b As Currency) As Long
    If a < b Then
        I64Cmp = -1
    ElseIf a > b Then
        I64Cmp = 1
    Else
        I64Cmp = 0
    End If
End Function

' Unsigned comparison.
Public Function I64UCmp(ByVal a As Currency, ByVal b As Currency) As Long
    Dim c As Long
    c = U32Cmp(I64Hi(a), I64Hi(b))
    If c < 0 Then
        I64UCmp = -1
    ElseIf c > 0 Then
        I64UCmp = 1
    Else
        I64UCmp = U32Cmp(I64Lo(a), I64Lo(b))
    End If
End Function

'--- addition / subtraction / negation -------------------------------------------

Public Function I64Add(ByVal a As Currency, ByVal b As Currency) As Currency
    Dim alo As Long
    Dim ahi As Long
    Dim blo As Long
    Dim bhi As Long
    Dim lo As Long
    Dim hi As Long
    alo = I64Lo(a): ahi = I64Hi(a)
    blo = I64Lo(b): bhi = I64Hi(b)
    lo = AddW32(alo, blo)
    If U32Less(lo, alo) Then
        hi = AddW32(AddW32(ahi, bhi), 1)
    Else
        hi = AddW32(ahi, bhi)
    End If
    I64Add = I64From(lo, hi)
End Function

Public Function I64Sub(ByVal a As Currency, ByVal b As Currency) As Currency
    I64Sub = I64Add(a, I64Neg(b))
End Function

Public Function I64Neg(ByVal a As Currency) As Currency
    Dim alo As Long
    Dim ahi As Long
    Dim lo As Long
    Dim hi As Long
    Dim carry As Long
    alo = I64Lo(a): ahi = I64Hi(a)
    lo = NegW32(alo)
    If alo = 0 Then carry = 1 Else carry = 0
    hi = AddW32(Not ahi, carry)
    I64Neg = I64From(lo, hi)
End Function

Public Function I64Abs(ByVal a As Currency) As Currency
    If I64IsNeg(a) Then
        I64Abs = I64Neg(a)
    Else
        I64Abs = a
    End If
End Function

'--- multiplication (low 64 bits) ------------------------------------------------

' 32 x 32 -> 64 (unsigned).
Private Sub U32Mul64(ByVal a As Long, ByVal b As Long, ByRef lo As Long, ByRef hi As Long)
    Dim a0 As Double
    Dim a1 As Double
    Dim b0 As Double
    Dim b1 As Double
    Dim p0 As Double
    Dim p1 As Double
    Dim p2 As Double
    Dim t As Double
    Dim c As Double
    Dim w0 As Double
    Dim w1 As Double
    Dim w2 As Double
    Dim w3 As Double

    a0 = CDbl(a And &HFFFF&)
    a1 = CDbl(U32Shr(a, 16) And &HFFFF&)
    b0 = CDbl(b And &HFFFF&)
    b1 = CDbl(U32Shr(b, 16) And &HFFFF&)

    p0 = a0 * b0
    p1 = a1 * b0 + a0 * b1
    p2 = a1 * b1

    t = p0: w0 = t - Int(t / 65536#) * 65536#: c = Int(t / 65536#)
    t = p1 + c: w1 = t - Int(t / 65536#) * 65536#: c = Int(t / 65536#)
    t = p2 + c: w2 = t - Int(t / 65536#) * 65536#: c = Int(t / 65536#)
    w3 = c - Int(c / 65536#) * 65536#     ' bits above 64 are discarded

    lo = DToU32(w0 + w1 * 65536#)
    hi = DToU32(w2 + w3 * 65536#)
End Sub

Public Function I64Mul(ByVal a As Currency, ByVal b As Currency) As Currency
    Dim alo As Long
    Dim ahi As Long
    Dim blo As Long
    Dim bhi As Long
    Dim pLo As Long
    Dim pHi As Long
    Dim lo As Long
    Dim hi As Long

    alo = I64Lo(a): ahi = I64Hi(a)
    blo = I64Lo(b): bhi = I64Hi(b)
    U32Mul64 alo, blo, pLo, pHi
    lo = pLo
    hi = AddW32(AddW32(pHi, MulW32(ahi, blo)), MulW32(alo, bhi))
    I64Mul = I64From(lo, hi)
End Function

'--- division / modulo -----------------------------------------------------------

' Unsigned 64 / 64. 'b' must not be zero.
Public Sub I64UDivMod(ByVal a As Currency, ByVal b As Currency, _
                      ByRef q As Currency, ByRef r As Currency)
    Dim i As Long
    q = I64Zero()
    r = I64Zero()
    For i = 63 To 0 Step -1
        r = I64Shl(r, 1)
        If I64Bit(a, i) Then r = I64Or(r, I64One())
        If I64UCmp(r, b) >= 0 Then
            r = I64Sub(r, b)
            q = I64Or(q, I64Shl(I64One(), i))
        End If
    Next i
End Sub

' Signed 64 / 64 with C truncation toward zero. 'b' must not be zero.
Public Sub I64DivMod(ByVal a As Currency, ByVal b As Currency, _
                     ByRef q As Currency, ByRef r As Currency)
    Dim negA As Boolean
    Dim negB As Boolean
    Dim ua As Currency
    Dim ub As Currency

    negA = I64IsNeg(a)
    negB = I64IsNeg(b)
    ua = I64Abs(a)
    ub = I64Abs(b)
    I64UDivMod ua, ub, q, r
    If negA Xor negB Then q = I64Neg(q)
    If negA Then r = I64Neg(r)
End Sub

' C '%' on signed 64-bit values (truncates toward zero). 'b' must not be zero.
Public Function I64Rem(ByVal a As Currency, ByVal b As Currency) As Currency
    Dim q As Currency
    Dim r As Currency
    I64DivMod a, b, q, r
    I64Rem = r
End Function

'--- bitwise ---------------------------------------------------------------------

Public Function I64And(ByVal a As Currency, ByVal b As Currency) As Currency
    I64And = I64From(I64Lo(a) And I64Lo(b), I64Hi(a) And I64Hi(b))
End Function

Public Function I64Or(ByVal a As Currency, ByVal b As Currency) As Currency
    I64Or = I64From(I64Lo(a) Or I64Lo(b), I64Hi(a) Or I64Hi(b))
End Function

Public Function I64Xor(ByVal a As Currency, ByVal b As Currency) As Currency
    I64Xor = I64From(I64Lo(a) Xor I64Lo(b), I64Hi(a) Xor I64Hi(b))
End Function

Public Function I64Not(ByVal a As Currency) As Currency
    I64Not = I64From(Not I64Lo(a), Not I64Hi(a))
End Function

Public Function I64Bit(ByVal a As Currency, ByVal i As Long) As Boolean
    If i >= 32 Then
        I64Bit = ((U32Shr(I64Hi(a), i - 32) And 1) <> 0)
    Else
        I64Bit = ((U32Shr(I64Lo(a), i) And 1) <> 0)
    End If
End Function

' Logical left shift. n must be in [0, 63].
Public Function I64Shl(ByVal a As Currency, ByVal n As Long) As Currency
    Dim lo As Long
    Dim hi As Long
    If n <= 0 Then
        I64Shl = a
        Exit Function
    End If
    If n >= 64 Then
        I64Shl = I64Zero()
        Exit Function
    End If
    lo = I64Lo(a)
    hi = I64Hi(a)
    If n >= 32 Then
        hi = U32Shl(lo, n - 32)
        lo = 0
    Else
        hi = U32Shl(hi, n) Or U32Shr(lo, 32 - n)
        lo = U32Shl(lo, n)
    End If
    I64Shl = I64From(lo, hi)
End Function

' Logical (unsigned) right shift. n must be in [0, 63].
Public Function I64Shr(ByVal a As Currency, ByVal n As Long) As Currency
    Dim lo As Long
    Dim hi As Long
    If n <= 0 Then
        I64Shr = a
        Exit Function
    End If
    If n >= 64 Then
        I64Shr = I64Zero()
        Exit Function
    End If
    lo = I64Lo(a)
    hi = I64Hi(a)
    If n >= 32 Then
        lo = U32Shr(hi, n - 32)
        hi = 0
    Else
        lo = U32Shr(lo, n) Or U32Shl(hi, 32 - n)
        hi = U32Shr(hi, n)
    End If
    I64Shr = I64From(lo, hi)
End Function

'--- double conversions ----------------------------------------------------------

Private Function Msb32(ByVal v As Long) As Long
    Dim i As Long
    If v = 0 Then
        Msb32 = -1
        Exit Function
    End If
    For i = 31 To 0 Step -1
        If (U32Shr(v, i) And 1) <> 0 Then
            Msb32 = i
            Exit Function
        End If
    Next i
    Msb32 = -1
End Function

' lua_numbertointeger: exact truncation toward zero, with the C range check
' (-2^63 <= n < 2^63). Returns False for NaN/inf/out-of-range.
Public Function I64FromDouble(ByVal n As Double, ByRef ok As Boolean) As Currency
    Dim lo As Long
    Dim hi As Long
    Dim sign As Boolean
    Dim exp As Long
    Dim e As Long
    Dim mantLo As Long
    Dim mantHi As Long
    Dim sig As Currency
    Dim mag As Currency

    ok = False
    If IsNaNValue(n) Or IsInfValue(n) Then Exit Function

    lo = MemGetLong(VarPtr(n))
    hi = MemGetLong(VarPtr(n) + 4)
    sign = (hi < 0)
    exp = U32Shr(hi, 20) And &H7FF
    mantLo = lo
    mantHi = hi And &HFFFFF

    If exp = 0 Then                       ' zero or subnormal
        I64FromDouble = I64Zero()
        ok = True
        Exit Function
    End If

    e = exp - 1023
    If e < 0 Then                         ' |n| < 1 -> truncates to 0
        I64FromDouble = I64Zero()
        ok = True
        Exit Function
    End If

    If e >= 63 Then                       ' >= 2^63 or < -2^63
        If sign And e = 63 And mantLo = 0 And mantHi = 0 Then
            I64FromDouble = I64Min()      ' exactly -2^63
            ok = True
        End If
        Exit Function
    End If

    ' 53-bit significand: implicit 1 at bit 52.
    sig = I64From(mantLo, &H100000 Or mantHi)

    If e >= 52 Then
        mag = I64Shl(sig, e - 52)
    Else
        mag = I64Shr(sig, 52 - e)
    End If

    If sign And Not I64IsZero(mag) Then mag = I64Neg(mag)
    I64FromDouble = mag
    ok = True
End Function

' Convert a signed 64-bit integer to Double, rounding to nearest-even like the
' C cast. Builds the IEEE-754 bits directly (VB6 CDbl(CDec) is not exact here).
Public Function I64ToDouble(ByVal a As Currency) As Double
    Dim sign As Boolean
    Dim mag As Currency
    Dim msb As Long
    Dim sig As Currency
    Dim shift As Long
    Dim roundBit As Boolean
    Dim sticky As Boolean
    Dim mask As Currency
    Dim expBits As Long
    Dim dHi As Long
    Dim dLo As Long

    If I64IsZero(a) Then
        I64ToDouble = 0#
        Exit Function
    End If

    sign = I64IsNeg(a)
    mag = I64Abs(a)

    If I64Hi(mag) <> 0 Then
        msb = 32 + Msb32(I64Hi(mag))
    Else
        msb = Msb32(I64Lo(mag))
    End If

    If msb <= 52 Then
        sig = I64Shl(mag, 52 - msb)
    Else
        shift = msb - 52
        sig = I64Shr(mag, shift)
        roundBit = I64Bit(mag, shift - 1)
        If shift > 1 Then
            mask = I64Sub(I64Shl(I64One(), shift - 1), I64One())
            sticky = Not I64IsZero(I64And(mag, mask))
        Else
            sticky = False
        End If
        If roundBit And (sticky Or ((I64Lo(sig) And 1) <> 0)) Then
            sig = I64Add(sig, I64One())
            If I64Hi(sig) And &H200000 Then     ' carried into bit 53
                sig = I64Shr(sig, 1)
                msb = msb + 1
            End If
        End If
    End If

    expBits = msb + 1023
    dHi = (expBits And &H7FF) * &H100000 Or (I64Hi(sig) And &HFFFFF)
    If sign Then dHi = dHi Or &H80000000
    dLo = I64Lo(sig)
    I64ToDouble = MakeDoubleBits(dLo, dHi)
End Function

Public Function I64InLongRange(ByVal v As Currency) As Boolean
    I64InLongRange = (I64Cmp(v, I64FromLong(-2147483647 - 1)) >= 0) And _
                     (I64Cmp(v, I64FromLong(2147483647)) <= 0)
End Function

'--- decimal string --------------------------------------------------------------

Public Function I64ToStr(ByVal a As Currency) As String
    Dim neg As Boolean
    Dim m As Currency
    Dim q As Currency
    Dim r As Currency
    Dim s As String
    Dim digit As Long

    If I64IsZero(a) Then
        I64ToStr = "0"
        Exit Function
    End If
    neg = I64IsNeg(a)
    If neg Then m = I64Neg(a) Else m = a
    s = ""
    Do
        I64UDivMod m, I64FromLong(10), q, r
        digit = I64Lo(r)
        s = Chr$(48 + digit) & s
        m = q
    Loop While Not I64IsZero(m)
    If neg Then s = "-" & s
    I64ToStr = s
End Function

'--- small helpers ---------------------------------------------------------------

' Convert an exact Double integer in [0, 2^32-1] to its raw Long bit pattern.
Private Function DToU32(ByVal d As Double) As Long
    If d > 2147483647# Then
        DToU32 = CLng(d - 4294967296#)
    Else
        DToU32 = CLng(d)
    End If
End Function
