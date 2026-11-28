Attribute VB_Name = "mMathLib"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\lmathlib.c (781 lines)
' Header : lualib.h
' Role   : Standard mathematical library, including the xoshiro256** PRNG
' Status : COMPLETE (verified by TestMathLib)
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'
' Random generator notes
' ----------------------
' lua_Integer is 32-bit in this port, so lmathlib.c selects its fallback branch
' and represents a 64-bit value as two 32-bit halves (Rand64 = {h, l}). The
' implementation below keeps exactly that representation in a 32-byte userdata
' block: state[i] occupies bytes i*8 .. i*8+7 (h at +0, l at +4).
'
' Function checklist (source line, C name):
'   [x]    29  math_abs
'   [x]    40  math_sin
'   [x]    45  math_cos
'   [x]    50  math_tan
'   [x]    55  math_asin
'   [x]    60  math_acos
'   [x]    65  math_atan
'   [x]    73  math_toint
'   [x]    86  pushnumint
'   [x]    95  math_floor
'   [x]   106  math_ceil
'   [x]   117  math_fmod
'   [x]   139  math_modf
'   [x]   156  math_sqrt
'   [x]   162  math_ult
'   [x]   169  math_log
'   [x]   190  math_exp
'   [x]   195  math_deg
'   [x]   200  math_rad
'   [x]   206  math_min
'   [x]   220  math_max
'   [x]   234  math_type
'   [x]   320  nextrand (64-bit halves)
'   [x]   351  I2d
'   [x]   549  project
'   [x]   574  math_random
'   [x]   609  setseed
'   [x]   628  randseed
'   [x]   635  math_randomseed
'   [x]   659  setrandfunc
'   [x]   768  luaopen_math
'
' The deprecated LUA_COMPAT_MATHLIB functions (cosh/sinh/tanh/pow/frexp/ldexp/
' log10/atan2) are not registered, matching the default Lua build.
'===============================================================================
Option Explicit

Private Const MATH_PI As Double = 3.141592653589793#
Private Const RANSTATE_SIZE As Long = 32

'--- simple wrappers ------------------------------------------------------------

' lbaselib-style fail value
Private Function pushfail(ByVal L As Long) As Long
    lua_pushnil L
    pushfail = 1
End Function

' lmathlib.c:86  static void pushnumint (lua_State *L, lua_Number d)
Private Sub pushnumint(ByVal L As Long, ByVal d As Double)
    Dim n As Currency
    Dim ok As Boolean
    n = I64FromDouble(d, ok)
    If ok Then
        lua_pushinteger64 L, n
    Else
        lua_pushnumber L, d
    End If
End Sub

'--- elementary functions -------------------------------------------------------

' lmathlib.c:29  static int math_abs (lua_State *L)
Private Function math_abs(ByVal L As Long) As Long
    Dim n As Currency
    If lua_isinteger(L, 1) Then
        n = lua_tointeger64(L, 1)
        If I64IsNeg(n) Then n = I64Neg(n)
        lua_pushinteger64 L, n
    Else
        lua_pushnumber L, l_fabs(luaL_checknumber(L, 1))
    End If
    math_abs = 1
End Function

' lmathlib.c:40  static int math_sin (lua_State *L)
Private Function math_sin(ByVal L As Long) As Long
    lua_pushnumber L, l_sin(luaL_checknumber(L, 1))
    math_sin = 1
End Function

' lmathlib.c:45  static int math_cos (lua_State *L)
Private Function math_cos(ByVal L As Long) As Long
    lua_pushnumber L, l_cos(luaL_checknumber(L, 1))
    math_cos = 1
End Function

' lmathlib.c:50  static int math_tan (lua_State *L)
Private Function math_tan(ByVal L As Long) As Long
    lua_pushnumber L, l_tan(luaL_checknumber(L, 1))
    math_tan = 1
End Function

' lmathlib.c:55  static int math_asin (lua_State *L)
Private Function math_asin(ByVal L As Long) As Long
    lua_pushnumber L, l_asin(luaL_checknumber(L, 1))
    math_asin = 1
End Function

' lmathlib.c:60  static int math_acos (lua_State *L)
Private Function math_acos(ByVal L As Long) As Long
    lua_pushnumber L, l_acos(luaL_checknumber(L, 1))
    math_acos = 1
End Function

' lmathlib.c:65  static int math_atan (lua_State *L)
Private Function math_atan(ByVal L As Long) As Long
    Dim y As Double
    Dim x As Double
    y = luaL_checknumber(L, 1)
    x = luaL_optnumber(L, 2, 1#)
    lua_pushnumber L, l_atan2(y, x)
    math_atan = 1
End Function

' lmathlib.c:73  static int math_toint (lua_State *L)
Private Function math_toint(ByVal L As Long) As Long
    Dim valid As Long
    Dim n As Currency
    valid = 0
    n = lua_tointegerx64(L, 1, VarPtr(valid))
    If valid <> 0 Then
        lua_pushinteger64 L, n
    Else
        luaL_checkany L, 1
        math_toint = pushfail(L)
        Exit Function
    End If
    math_toint = 1
End Function

' lmathlib.c:95  static int math_floor (lua_State *L)
Private Function math_floor(ByVal L As Long) As Long
    Dim d As Double
    If lua_isinteger(L, 1) Then
        lua_settop L, 1
    Else
        d = l_floor(luaL_checknumber(L, 1))
        pushnumint L, d
    End If
    math_floor = 1
End Function

' lmathlib.c:106  static int math_ceil (lua_State *L)
Private Function math_ceil(ByVal L As Long) As Long
    Dim d As Double
    If lua_isinteger(L, 1) Then
        lua_settop L, 1
    Else
        d = l_ceil(luaL_checknumber(L, 1))
        pushnumint L, d
    End If
    math_ceil = 1
End Function

' lmathlib.c:117  static int math_fmod (lua_State *L)
Private Function math_fmod(ByVal L As Long) As Long
    Dim d As Currency
    If lua_isinteger(L, 1) <> 0 And lua_isinteger(L, 2) <> 0 Then
        d = lua_tointeger64(L, 2)
        If I64IsZero(d) Then
            luaL_argcheck L, False, 2, AllocCStringA("zero")
        ElseIf I64Eq(d, I64MinusOne()) Then
            ' avoid overflow with mininteger / -1
            lua_pushinteger64 L, I64Zero()
        Else
            lua_pushinteger64 L, I64Rem(lua_tointeger64(L, 1), d)
        End If
    Else
        lua_pushnumber L, l_fmod(luaL_checknumber(L, 1), luaL_checknumber(L, 2))
    End If
    math_fmod = 1
End Function

' lmathlib.c:139  static int math_modf (lua_State *L)
Private Function math_modf(ByVal L As Long) As Long
    Dim n As Double
    Dim ip As Double
    If lua_isinteger(L, 1) Then
        lua_settop L, 1
        lua_pushnumber L, 0#
    Else
        n = luaL_checknumber(L, 1)
        If l_lt(n, 0#) Then
            ip = l_ceil(n)
        Else
            ip = l_floor(n)
        End If
        pushnumint L, ip
        If l_eq(n, ip) Then
            lua_pushnumber L, 0#
        Else
            lua_pushnumber L, l_sub(n, ip)
        End If
    End If
    math_modf = 2
End Function

' lmathlib.c:156  static int math_sqrt (lua_State *L)
Private Function math_sqrt(ByVal L As Long) As Long
    lua_pushnumber L, l_sqrt(luaL_checknumber(L, 1))
    math_sqrt = 1
End Function

' lmathlib.c:162  static int math_ult (lua_State *L)
Private Function math_ult(ByVal L As Long) As Long
    Dim a As Currency
    Dim b As Currency
    a = luaL_checkinteger64(L, 1)
    b = luaL_checkinteger64(L, 2)
    lua_pushboolean L, (I64UCmp(a, b) < 0)
    math_ult = 1
End Function

' lmathlib.c:169  static int math_log (lua_State *L)
Private Function math_log(ByVal L As Long) As Long
    Dim x As Double
    Dim res As Double
    Dim base As Double
    x = luaL_checknumber(L, 1)
    If lua_isnoneornil(L, 2) <> 0 Then
        res = l_log(x)
    Else
        base = luaL_checknumber(L, 2)
        If base = 2# Then
            res = l_log2(x)
        ElseIf base = 10# Then
            res = l_log10(x)
        Else
            res = l_log(x) / l_log(base)
        End If
    End If
    lua_pushnumber L, res
    math_log = 1
End Function

' lmathlib.c:190  static int math_exp (lua_State *L)
Private Function math_exp(ByVal L As Long) As Long
    lua_pushnumber L, l_exp(luaL_checknumber(L, 1))
    math_exp = 1
End Function

' lmathlib.c:195  static int math_deg (lua_State *L)
Private Function math_deg(ByVal L As Long) As Long
    lua_pushnumber L, luaL_checknumber(L, 1) * (180# / MATH_PI)
    math_deg = 1
End Function

' lmathlib.c:200  static int math_rad (lua_State *L)
Private Function math_rad(ByVal L As Long) As Long
    lua_pushnumber L, luaL_checknumber(L, 1) * (MATH_PI / 180#)
    math_rad = 1
End Function

' lmathlib.c:206  static int math_min (lua_State *L)
Private Function math_min(ByVal L As Long) As Long
    Dim n As Long
    Dim imin As Long
    Dim i As Long
    n = lua_gettop(L)
    imin = 1
    luaL_argcheck L, (n >= 1), 1, AllocCStringA("value expected")
    For i = 2 To n
        If lua_compare(L, i, imin, LUA_OPLT) <> 0 Then imin = i
    Next i
    lua_pushvalue L, imin
    math_min = 1
End Function

' lmathlib.c:220  static int math_max (lua_State *L)
Private Function math_max(ByVal L As Long) As Long
    Dim n As Long
    Dim imax As Long
    Dim i As Long
    n = lua_gettop(L)
    imax = 1
    luaL_argcheck L, (n >= 1), 1, AllocCStringA("value expected")
    For i = 2 To n
        If lua_compare(L, imax, i, LUA_OPLT) <> 0 Then imax = i
    Next i
    lua_pushvalue L, imax
    math_max = 1
End Function

' lmathlib.c:234  static int math_type (lua_State *L)
Private Function math_type(ByVal L As Long) As Long
    If lua_type(L, 1) = LUA_TNUMBER Then
        If lua_isinteger(L, 1) Then
            lua_pushstring L, AllocCStringA("integer")
        Else
            lua_pushstring L, AllocCStringA("float")
        End If
    Else
        luaL_checkany L, 1
        math_type = pushfail(L)
        Exit Function
    End If
    math_type = 1
End Function

'--- xoshiro256** (64-bit value as two 32-bit halves) ---------------------------
'
' Rand64 is stored as {h, l}: h at offset +0, l at +4. All helpers use the
' unsigned 32-bit primitives in mPlatform; VB6 Long is the bit container.

' i << n, for 0 < n < 32
Private Sub rnIshl(ByVal h As Long, ByVal l As Long, ByVal n As Long, _
                   ByRef oh As Long, ByRef ol As Long)
    oh = U32Shl(h, n) Or U32Shr(l, 32 - n)
    ol = U32Shl(l, n)
End Sub

' i1 + i2, discarding bits above 64
Private Sub rnIadd(ByVal h1 As Long, ByVal l1 As Long, _
                   ByVal h2 As Long, ByVal l2 As Long, _
                   ByRef oh As Long, ByRef ol As Long)
    Dim lo As Long
    lo = AddW32(l1, l2)
    oh = AddW32(h1, h2)
    If U32Less(lo, l1) Then oh = AddW32(oh, 1)  ' carry
    ol = lo
End Sub

' i * 5
Private Sub rnTimes5(ByVal h As Long, ByVal l As Long, _
                     ByRef oh As Long, ByRef ol As Long)
    Dim sh As Long
    Dim sl As Long
    rnIshl h, l, 2, sh, sl
    rnIadd sh, sl, h, l, oh, ol
End Sub

' i * 9
Private Sub rnTimes9(ByVal h As Long, ByVal l As Long, _
                     ByRef oh As Long, ByRef ol As Long)
    Dim sh As Long
    Dim sl As Long
    rnIshl h, l, 3, sh, sl
    rnIadd sh, sl, h, l, oh, ol
End Sub

' rotate left, 0 < n < 32
Private Sub rnRotl(ByVal h As Long, ByVal l As Long, ByVal n As Long, _
                   ByRef oh As Long, ByRef ol As Long)
    Dim rh As Long
    Dim rl As Long
    rh = U32Shl(h, n) Or U32Shr(l, 32 - n)
    rl = U32Shr(h, 32 - n) Or U32Shl(l, n)
    oh = rh
    ol = rl
End Sub

' rotate left, 32 < n < 64
Private Sub rnRotl1(ByVal h As Long, ByVal l As Long, ByVal n As Long, _
                    ByRef oh As Long, ByRef ol As Long)
    Dim m As Long
    Dim rh As Long
    Dim rl As Long
    m = 64 - n
    rh = U32Shr(h, m) Or U32Shl(l, 32 - m)
    rl = U32Shl(h, 32 - m) Or U32Shr(l, m)
    oh = rh
    ol = rl
End Sub

' lmathlib.c:456  nextrand
Private Sub rand64Next(ByVal sp As Long, ByRef resH As Long, ByRef resL As Long)
    Dim s0h As Long, s0l As Long
    Dim s1h As Long, s1l As Long
    Dim s2h As Long, s2l As Long
    Dim s3h As Long, s3l As Long
    Dim ah As Long, al As Long
    Dim bh As Long, bl As Long
    Dim th As Long, tl As Long
    Dim rh As Long, rl As Long

    s0h = MemGetLong(sp + 0):  s0l = MemGetLong(sp + 4)
    s1h = MemGetLong(sp + 8):  s1l = MemGetLong(sp + 12)
    s2h = MemGetLong(sp + 16): s2l = MemGetLong(sp + 20)
    s3h = MemGetLong(sp + 24): s3l = MemGetLong(sp + 28)

    ' res = times9(rotl(times5(state[1]), 7))
    rnTimes5 s1h, s1l, ah, al
    rnRotl ah, al, 7, bh, bl
    rnTimes9 bh, bl, rh, rl

    ' t = Ishl(state[1], 17)
    rnIshl s1h, s1l, 17, th, tl

    s2h = s2h Xor s0h:  s2l = s2l Xor s0l   ' state[2] ^= state[0]
    s3h = s3h Xor s1h:  s3l = s3l Xor s1l   ' state[3] ^= state[1]
    s1h = s1h Xor s2h:  s1l = s1l Xor s2l   ' state[1] ^= state[2]
    s0h = s0h Xor s3h:  s0l = s0l Xor s3l   ' state[0] ^= state[3]
    s2h = s2h Xor th:   s2l = s2l Xor tl    ' state[2] ^= t

    rnRotl1 s3h, s3l, 45, ah, al              ' state[3] = rotl1(state[3], 45)

    MemPutLong sp + 0, s0h:  MemPutLong sp + 4, s0l
    MemPutLong sp + 8, s1h:  MemPutLong sp + 12, s1l
    MemPutLong sp + 16, s2h: MemPutLong sp + 20, s2l
    MemPutLong sp + 24, ah:  MemPutLong sp + 28, al

    resH = rh
    resL = rl
End Sub

' lmathlib.c:509  I2d (32 < FIGS <= 64; FIGS = 53 for lua_Number = double)
Private Function randI2d(ByVal h As Long, ByVal l As Long) As Double
    Dim hd As Double
    Dim ld As Double
    ' shiftHI = 2^20 * 2, shiftLOW = 64 - 53 = 11, scaleFIG = 2^-53
    hd = U32ToDouble(h) * 2097152#                 ' 2^21
    ld = U32ToDouble(U32Shr(l, 11))                ' drop 11 low bits
    randI2d = (hd + ld) / 9007199254740992#        ' 2^53
End Function

' lmathlib.c:549  project
Private Function project64(ByVal ran As Currency, ByVal n As Currency, ByVal sp As Long) As Currency
    Dim lim As Currency
    Dim rh As Long
    Dim rl As Long

    If I64IsZero(I64And(n, I64Add(n, I64One()))) Then
        ' n + 1 is a power of 2: no bias
        project64 = I64And(ran, n)
        Exit Function
    End If

    lim = n
    lim = I64Or(lim, I64Shr(lim, 1))
    lim = I64Or(lim, I64Shr(lim, 2))
    lim = I64Or(lim, I64Shr(lim, 4))
    lim = I64Or(lim, I64Shr(lim, 8))
    lim = I64Or(lim, I64Shr(lim, 16))
    lim = I64Or(lim, I64Shr(lim, 32))

    Do
        ran = I64And(ran, lim)
        If I64UCmp(ran, n) <= 0 Then Exit Do
        rand64Next sp, rh, rl
        ran = I64From(rl, rh)
    Loop

    project64 = ran
End Function

' lmathlib.c:574  static int math_random (lua_State *L)
Private Function math_random(ByVal L As Long) As Long
    Dim low As Currency
    Dim up As Currency
    Dim p As Currency
    Dim sp As Long
    Dim rh As Long
    Dim rl As Long

    sp = lua_touserdata(L, lua_upvalueindex(1))
    rand64Next sp, rh, rl

    Select Case lua_gettop(L)
        Case 0
            lua_pushnumber L, randI2d(rh, rl)
            math_random = 1
            Exit Function
        Case 1
            low = I64One()
            up = luaL_checkinteger64(L, 1)
            If I64IsZero(up) Then
                lua_pushinteger64 L, I64From(rl, rh)
                math_random = 1
                Exit Function
            End If
        Case 2
            low = luaL_checkinteger64(L, 1)
            up = luaL_checkinteger64(L, 2)
        Case Else
            math_random = luaL_error(L, "wrong number of arguments")
            Exit Function
    End Select

    luaL_argcheck L, (I64Cmp(low, up) <= 0), 1, AllocCStringA("interval is empty")
    p = project64(I64From(rl, rh), I64Sub(up, low), sp)
    lua_pushinteger64 L, I64Add(p, low)
    math_random = 1
End Function

' lmathlib.c:609  setseed
Private Sub mathSetseed(ByVal L As Long, ByVal sp As Long, _
                        ByVal n1 As Currency, ByVal n2 As Currency)
    Dim i As Long
    Dim rh As Long
    Dim rl As Long

    MemPutLong sp + 0, I64Hi(n1):  MemPutLong sp + 4, I64Lo(n1)
    MemPutLong sp + 8, 0:          MemPutLong sp + 12, &HFF    ' avoid a zero state
    MemPutLong sp + 16, I64Hi(n2): MemPutLong sp + 20, I64Lo(n2)
    MemPutLong sp + 24, 0:         MemPutLong sp + 28, 0

    For i = 1 To 16
        rand64Next sp, rh, rl
    Next i

    lua_pushinteger64 L, n1
    lua_pushinteger64 L, n2
End Sub

' lmathlib.c:628  randseed
Private Sub mathRandseed(ByVal L As Long, ByVal sp As Long)
    Dim seed1 As Currency
    Dim seed2 As Currency
    seed1 = I64From(crt_time(0), 0)
    seed2 = I64From(L, 0)
    mathSetseed L, sp, seed1, seed2
End Sub

' lmathlib.c:635  static int math_randomseed (lua_State *L)
Private Function math_randomseed(ByVal L As Long) As Long
    Dim sp As Long
    Dim n1 As Currency
    Dim n2 As Currency
    sp = lua_touserdata(L, lua_upvalueindex(1))
    If lua_isnone(L, 1) <> 0 Then
        mathRandseed L, sp
    Else
        n1 = luaL_checkinteger64(L, 1)
        n2 = luaL_optinteger64(L, 2, I64Zero())
        mathSetseed L, sp, n1, n2
    End If
    math_randomseed = 2
End Function

' lmathlib.c:659  static void setrandfunc (lua_State *L)
Private Sub setrandfunc(ByVal L As Long)
    Dim regs(0 To 5) As Long
    Dim sp As Long

    sp = lua_newuserdatauv(L, RANSTATE_SIZE, 0)
    mathRandseed L, sp
    lua_pop L, 2

    regs(0) = AllocCStringA("random"):     regs(1) = FnPtr(AddressOf math_random)
    regs(2) = AllocCStringA("randomseed"): regs(3) = FnPtr(AddressOf math_randomseed)
    regs(4) = 0: regs(5) = 0

    luaL_setfuncs L, VarPtr(regs(0)), 1
    MemFree regs(0)
    MemFree regs(2)
End Sub

'--- library registration -------------------------------------------------------

' lmathlib.c:768  LUAMOD_API int luaopen_math (lua_State *L)
Public Function luaopen_math(ByVal L As Long) As Long
    Dim regs(0 To 55) As Long
    Dim i As Long

    regs(0) = AllocCStringA("abs"):       regs(1) = FnPtr(AddressOf math_abs)
    regs(2) = AllocCStringA("acos"):      regs(3) = FnPtr(AddressOf math_acos)
    regs(4) = AllocCStringA("asin"):      regs(5) = FnPtr(AddressOf math_asin)
    regs(6) = AllocCStringA("atan"):      regs(7) = FnPtr(AddressOf math_atan)
    regs(8) = AllocCStringA("ceil"):      regs(9) = FnPtr(AddressOf math_ceil)
    regs(10) = AllocCStringA("cos"):      regs(11) = FnPtr(AddressOf math_cos)
    regs(12) = AllocCStringA("deg"):      regs(13) = FnPtr(AddressOf math_deg)
    regs(14) = AllocCStringA("exp"):      regs(15) = FnPtr(AddressOf math_exp)
    regs(16) = AllocCStringA("tointeger"): regs(17) = FnPtr(AddressOf math_toint)
    regs(18) = AllocCStringA("floor"):    regs(19) = FnPtr(AddressOf math_floor)
    regs(20) = AllocCStringA("fmod"):     regs(21) = FnPtr(AddressOf math_fmod)
    regs(22) = AllocCStringA("ult"):      regs(23) = FnPtr(AddressOf math_ult)
    regs(24) = AllocCStringA("log"):      regs(25) = FnPtr(AddressOf math_log)
    regs(26) = AllocCStringA("max"):      regs(27) = FnPtr(AddressOf math_max)
    regs(28) = AllocCStringA("min"):      regs(29) = FnPtr(AddressOf math_min)
    regs(30) = AllocCStringA("modf"):     regs(31) = FnPtr(AddressOf math_modf)
    regs(32) = AllocCStringA("rad"):      regs(33) = FnPtr(AddressOf math_rad)
    regs(34) = AllocCStringA("sin"):      regs(35) = FnPtr(AddressOf math_sin)
    regs(36) = AllocCStringA("sqrt"):     regs(37) = FnPtr(AddressOf math_sqrt)
    regs(38) = AllocCStringA("tan"):      regs(39) = FnPtr(AddressOf math_tan)
    regs(40) = AllocCStringA("type"):     regs(41) = FnPtr(AddressOf math_type)
    regs(42) = AllocCStringA("random"):   regs(43) = 0
    regs(44) = AllocCStringA("randomseed"): regs(45) = 0
    regs(46) = AllocCStringA("pi"):       regs(47) = 0
    regs(48) = AllocCStringA("huge"):     regs(49) = 0
    regs(50) = AllocCStringA("maxinteger"): regs(51) = 0
    regs(52) = AllocCStringA("mininteger"): regs(53) = 0
    regs(54) = 0: regs(55) = 0

    lua_createtable L, 0, 27
    luaL_setfuncs L, VarPtr(regs(0)), 0
    For i = 0 To 53 Step 2
        If regs(i) <> 0 Then MemFree regs(i)
    Next i

    lua_pushnumber L, MATH_PI
    lua_setfield L, -2, AllocCStringA("pi")
    lua_pushnumber L, MakeInf()
    lua_setfield L, -2, AllocCStringA("huge")
    lua_pushinteger64 L, LUA_MAXINTEGER64()
    lua_setfield L, -2, AllocCStringA("maxinteger")
    lua_pushinteger64 L, LUA_MININTEGER64()
    lua_setfield L, -2, AllocCStringA("mininteger")

    setrandfunc L
    luaopen_math = 1
End Function
