Attribute VB_Name = "mCRT"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' C runtime layer.
'
' Lua calls a small, well-defined slice of libc.  This module provides the
' same operations with C-compatible semantics, using:
'   * VB6 code for string/memory scanning and math,
'   * msvcrt.dll (via DispCallFunc) for varargs printf and stdio/time,
'   * the Win32 heap from mPlatform for allocation.
'
' Names are prefixed with "crt_" (or "l_" for math) because several libc
' names collide with VB6 keywords/functions: Time, Date, Error, Name, Shell,
' Environ, Open, Close, Print, Write, Get, Put, Seek, Reset, ...
'
' Floating-point RETURNS through DispCallFunc crash VB6 on this platform, so
' strtod/floor/pow/... are implemented here in VB6 rather than forwarded.
'===============================================================================
Option Explicit

'--- Win32 imports --------------------------------------------------------------
Private Declare Function LoadLibraryA Lib "kernel32" (ByVal lpLibFileName As String) As Long
Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long
Private Declare Sub ExitProcess Lib "kernel32" (ByVal uExitCode As Long)

'--- msvcrt entry points (resolved once) ----------------------------------------
Private m_hMsvcrt As Long
Private m_hUcrt As Long
Private m_snprintfC99 As Boolean
Private m_pfn_sprintf As Long
Private m_pfn_snprintf As Long
Private m_pfn_fopen As Long
Private m_pfn_freopen As Long
Private m_pfn_fclose As Long
Private m_pfn_fread As Long
Private m_pfn_fwrite As Long
Private m_pfn_fseek As Long
Private m_pfn_ftell As Long
Private m_pfn_feof As Long
Private m_pfn_ferror As Long
Private m_pfn_fflush As Long
Private m_pfn_setvbuf As Long
Private m_pfn_tmpfile As Long
Private m_pfn_remove As Long
Private m_pfn_rename As Long
Private m_pfn_getenv As Long
Private m_pfn_system As Long
Private m_pfn_clock As Long
Private m_pfn_time As Long
Private m_pfn_strerror As Long
Private m_pfn_localtime As Long
Private m_pfn_gmtime As Long
Private m_pfn_mktime As Long
Private m_pfn_strftime As Long
Private m_pfn_setlocale As Long
Private m_pfn_tmpnam As Long
Private m_pfn_getc As Long
Private m_pfn_ungetc As Long
Private m_pfn_clearerr As Long
Private m_pfn_fileno As Long
Private m_pfn_iob As Long
Private m_pfn_popen As Long
Private m_pfn_pclose As Long
Private m_stdFiles(0 To 2) As Long
Private m_stdReady As Boolean

' stdio constants (Lua uses these through luaL_Stream and lstrlib)
' C names _IOFBF/_IOLBF/_IONBF cannot be used verbatim: VB6 identifiers
' may not start with an underscore. The leading underscore is dropped and the
' numeric values are unchanged.
Public Const SEEK_SET As Long = 0
Public Const SEEK_CUR As Long = 1
Public Const SEEK_END As Long = 2
Public Const IOFBF As Long = 0
Public Const IOLBF As Long = 1
Public Const IONBF As Long = 2

' struct tm (32-bit MSVC layout)
Public Const TM_SEC As Long = 0
Public Const TM_MIN As Long = 4
Public Const TM_HOUR As Long = 8
Public Const TM_MDAY As Long = 12
Public Const TM_MON As Long = 16
Public Const TM_YEAR As Long = 20
Public Const TM_WDAY As Long = 24
Public Const TM_YDAY As Long = 28
Public Const TM_ISDST As Long = 32
Public Const TM_SIZE As Long = 36

'--- initialisation -------------------------------------------------------------
Public Function CrtInit() As Boolean
    If m_hMsvcrt = 0 Then m_hMsvcrt = LoadLibraryA("msvcrt.dll")
    If m_hMsvcrt = 0 Then
        CrtInit = False
        Exit Function
    End If

    m_pfn_sprintf = GetProcAddress(m_hMsvcrt, "sprintf")
    ' snprintf: prefer the C99 implementation in the UCRT. The legacy
    ' msvcrt.dll only exports _snprintf, which does not NUL-terminate a
    ' truncated result. Lua 5.4's l_sprintf expects C99 snprintf.
    m_hUcrt = LoadLibraryA("ucrtbase.dll")
    If m_hUcrt <> 0 Then m_pfn_snprintf = GetProcAddress(m_hUcrt, "snprintf")
    If m_pfn_snprintf <> 0 Then
        m_snprintfC99 = True
    Else
        m_pfn_snprintf = GetProcAddress(m_hMsvcrt, "_snprintf")
    End If
    m_pfn_fopen = GetProcAddress(m_hMsvcrt, "fopen")
    m_pfn_freopen = GetProcAddress(m_hMsvcrt, "freopen")
    m_pfn_fclose = GetProcAddress(m_hMsvcrt, "fclose")
    m_pfn_fread = GetProcAddress(m_hMsvcrt, "fread")
    m_pfn_fwrite = GetProcAddress(m_hMsvcrt, "fwrite")
    m_pfn_fseek = GetProcAddress(m_hMsvcrt, "fseek")
    m_pfn_ftell = GetProcAddress(m_hMsvcrt, "ftell")
    m_pfn_feof = GetProcAddress(m_hMsvcrt, "feof")
    m_pfn_ferror = GetProcAddress(m_hMsvcrt, "ferror")
    m_pfn_fflush = GetProcAddress(m_hMsvcrt, "fflush")
    m_pfn_setvbuf = GetProcAddress(m_hMsvcrt, "setvbuf")
    m_pfn_tmpfile = GetProcAddress(m_hMsvcrt, "tmpfile")
    m_pfn_remove = GetProcAddress(m_hMsvcrt, "remove")
    m_pfn_rename = GetProcAddress(m_hMsvcrt, "rename")
    m_pfn_getenv = GetProcAddress(m_hMsvcrt, "getenv")
    m_pfn_system = GetProcAddress(m_hMsvcrt, "system")
    m_pfn_clock = GetProcAddress(m_hMsvcrt, "clock")
    m_pfn_time = GetProcAddress(m_hMsvcrt, "time")
    m_pfn_strerror = GetProcAddress(m_hMsvcrt, "strerror")
    m_pfn_localtime = GetProcAddress(m_hMsvcrt, "localtime")
    m_pfn_gmtime = GetProcAddress(m_hMsvcrt, "gmtime")
    m_pfn_mktime = GetProcAddress(m_hMsvcrt, "mktime")
    m_pfn_strftime = GetProcAddress(m_hMsvcrt, "strftime")
    m_pfn_setlocale = GetProcAddress(m_hMsvcrt, "setlocale")
    m_pfn_tmpnam = GetProcAddress(m_hMsvcrt, "tmpnam")
    m_pfn_getc = GetProcAddress(m_hMsvcrt, "getc")
    If m_pfn_getc = 0 Then m_pfn_getc = GetProcAddress(m_hMsvcrt, "fgetc")
    m_pfn_ungetc = GetProcAddress(m_hMsvcrt, "ungetc")
    m_pfn_clearerr = GetProcAddress(m_hMsvcrt, "clearerr")
    m_pfn_fileno = GetProcAddress(m_hMsvcrt, "_fileno")
    m_pfn_iob = GetProcAddress(m_hMsvcrt, "__iob_func")
    m_pfn_popen = GetProcAddress(m_hMsvcrt, "_popen")
    m_pfn_pclose = GetProcAddress(m_hMsvcrt, "_pclose")

    CrtInit = (m_pfn_sprintf <> 0)
End Function

'--- ctype helpers --------------------------------------------------------------
Public Function crt_isdigit(ByVal c As Long) As Boolean
    crt_isdigit = (c >= 48 And c <= 57)
End Function

Public Function crt_isspace(ByVal c As Long) As Boolean
    crt_isspace = (c = 32 Or (c >= 9 And c <= 13))
End Function

Public Function crt_isalpha(ByVal c As Long) As Boolean
    crt_isalpha = ((c >= 65 And c <= 90) Or (c >= 97 And c <= 122))
End Function

Public Function crt_isalnum(ByVal c As Long) As Boolean
    crt_isalnum = (crt_isalpha(c) Or crt_isdigit(c))
End Function

Public Function crt_tolower(ByVal c As Long) As Long
    If c >= 65 And c <= 90 Then crt_tolower = c + 32 Else crt_tolower = c
End Function

Public Function crt_toupper(ByVal c As Long) As Long
    If c >= 97 And c <= 122 Then crt_toupper = c - 32 Else crt_toupper = c
End Function

'--- memory ---------------------------------------------------------------------
Public Sub crt_memcpy(ByVal dst As Long, ByVal src As Long, ByVal n As Long)
    MemCopy dst, src, n
End Sub

Public Sub crt_memmove(ByVal dst As Long, ByVal src As Long, ByVal n As Long)
    MemMove dst, src, n
End Sub

Public Sub crt_memset(ByVal p As Long, ByVal v As Long, ByVal n As Long)
    MemFill p, v, n
End Sub

Public Function crt_memcmp(ByVal a As Long, ByVal b As Long, ByVal n As Long) As Long
    crt_memcmp = MemCmp(a, b, n)
End Function

Public Function crt_memchr(ByVal p As Long, ByVal v As Long, ByVal n As Long) As Long
    crt_memchr = MemChr(p, v, n)
End Function

'--- strings --------------------------------------------------------------------
Public Function crt_strlen(ByVal p As Long) As Long
    Dim n As Long
    If p = 0 Then Exit Function
    Do While MemGetByte(p + n) <> 0
        n = n + 1
    Loop
    crt_strlen = n
End Function

Public Function crt_strcmp(ByVal a As Long, ByVal b As Long) As Long
    Dim ca As Long
    Dim cb As Long
    Do
        ca = MemGetByte(a)
        cb = MemGetByte(b)
        If ca <> cb Then
            If ca < cb Then crt_strcmp = -1 Else crt_strcmp = 1
            Exit Function
        End If
        If ca = 0 Then
            crt_strcmp = 0
            Exit Function
        End If
        a = a + 1
        b = b + 1
    Loop
End Function

Public Function crt_strncmp(ByVal a As Long, ByVal b As Long, ByVal n As Long) As Long
    Dim i As Long
    Dim ca As Long
    Dim cb As Long
    For i = 0 To n - 1
        ca = MemGetByte(a + i)
        cb = MemGetByte(b + i)
        If ca <> cb Then
            If ca < cb Then crt_strncmp = -1 Else crt_strncmp = 1
            Exit Function
        End If
        If ca = 0 Then
            crt_strncmp = 0
            Exit Function
        End If
    Next i
    crt_strncmp = 0
End Function

Public Function crt_strchr(ByVal p As Long, ByVal c As Long) As Long
    Dim ch As Long
    c = c And &HFF
    Do
        ch = MemGetByte(p)
        If ch = c Then
            crt_strchr = p
            Exit Function
        End If
        If ch = 0 Then Exit Function
        p = p + 1
    Loop
End Function

Public Function crt_strrchr(ByVal p As Long, ByVal c As Long) As Long
    Dim last As Long
    Dim ch As Long
    c = c And &HFF
    Do
        ch = MemGetByte(p)
        If ch = c Then last = p
        If ch = 0 Then Exit Do
        p = p + 1
    Loop
    If c = 0 Then crt_strrchr = p Else crt_strrchr = last
End Function

Public Function crt_strcpy(ByVal dst As Long, ByVal src As Long) As Long
    Dim c As Long
    Dim q As Long
    q = dst
    Do
        c = MemGetByte(src)
        MemPutByte q, c
        q = q + 1
        src = src + 1
    Loop While c <> 0
    crt_strcpy = dst
End Function

Public Function crt_strncpy(ByVal dst As Long, ByVal src As Long, ByVal n As Long) As Long
    Dim i As Long
    Dim c As Long
    For i = 0 To n - 1
        c = MemGetByte(src + i)
        MemPutByte dst + i, c
        If c = 0 Then Exit For
    Next i
    crt_strncpy = dst
End Function

Public Function crt_strstr(ByVal hay As Long, ByVal needle As Long) As Long
    Dim n As Long
    Dim i As Long
    Dim j As Long
    Dim ok As Boolean
    n = crt_strlen(needle)
    If n = 0 Then
        crt_strstr = hay
        Exit Function
    End If
    Do
        If MemGetByte(hay) = 0 Then Exit Function
        ok = True
        For j = 0 To n - 1
            If MemGetByte(hay + j) <> MemGetByte(needle + j) Then
                ok = False
                Exit For
            End If
        Next j
        If ok Then
            crt_strstr = hay
            Exit Function
        End If
        hay = hay + 1
    Loop
End Function

Public Function crt_strpbrk(ByVal s As Long, ByVal accept As Long) As Long
    Dim i As Long
    Do
        If MemGetByte(s) = 0 Then Exit Function      ' not found
        i = 0
        Do
            If MemGetByte(accept + i) = 0 Then Exit Do
            If MemGetByte(accept + i) = MemGetByte(s) Then
                crt_strpbrk = s
                Exit Function
            End If
            i = i + 1
        Loop
        s = s + 1
    Loop
End Function

Public Function crt_strspn(ByVal s As Long, ByVal accept As Long) As Long
    Dim n As Long
    Dim i As Long
    Dim c As Long
    Do
        c = MemGetByte(s + n)
        If c = 0 Then Exit Do
        i = 0
        Do
            If MemGetByte(accept + i) = 0 Then Exit Do
            If MemGetByte(accept + i) = c Then Exit Do
            i = i + 1
        Loop
        If MemGetByte(accept + i) = 0 Then Exit Do ' character not accepted
        n = n + 1
    Loop
    crt_strspn = n
End Function

Public Function crt_strerror(ByVal errnum As Long) As Long
    If m_pfn_strerror = 0 Then Exit Function
    crt_strerror = CDecl1Int(m_pfn_strerror, errnum)
End Function

'--- numeric parsing ------------------------------------------------------------
' C strtod semantics: whitespace, sign, decimal/hex/Inf/NaN, endptr.
Public Function crt_strtod(ByVal s As Long, ByVal endptr As Long) As Double
    Dim p As Long
    Dim start As Long
    Dim q As Long
    Dim qSave As Long
    Dim c As Long
    Dim neg As Boolean
    Dim anyDigits As Boolean
    Dim d As Double
    Dim mant As Double
    Dim invScale As Double
    Dim hd As Long
    Dim ev As Long
    Dim esign As Long
    Dim numStart As Long

    start = s
    p = s

    Do While crt_isspace(MemGetByte(p))
        p = p + 1
    Loop

    c = MemGetByte(p)
    If c = 43 Or c = 45 Then
        neg = (c = 45)
        p = p + 1
    End If

    ' Inf / Infinity / NaN
    If MatchWordCI(p, "infinity") Then
        p = p + 8
        d = MakeInf()
        If neg Then d = -d
        GoTo HaveNumber
    ElseIf MatchWordCI(p, "inf") Then
        p = p + 3
        d = MakeInf()
        If neg Then d = -d
        GoTo HaveNumber
    ElseIf MatchWordCI(p, "nan") Then
        p = p + 3
        d = MakeNaN()
        GoTo HaveNumber
    End If

    ' Hexadecimal floating point: 0x<hex>[.<hex>][p[+-]<dec>]
    If MemGetByte(p) = 48 Then
        If MemGetByte(p + 1) = 120 Or MemGetByte(p + 1) = 88 Then
            q = p + 2
            mant = 0#
            anyDigits = False
            Do
                hd = HexVal(MemGetByte(q))
                If hd < 0 Then Exit Do
                mant = mant * 16# + hd
                anyDigits = True
                q = q + 1
            Loop
            If MemGetByte(q) = 46 Then
                q = q + 1
                invScale = 1# / 16#
                Do
                    hd = HexVal(MemGetByte(q))
                    If hd < 0 Then Exit Do
                    mant = mant + hd * invScale
                    invScale = invScale / 16#
                    anyDigits = True
                    q = q + 1
                Loop
            End If
            If Not anyDigits Then GoTo NoNumber
            esign = 1
            ev = 0
            If MemGetByte(q) = 112 Or MemGetByte(q) = 80 Then
                qSave = q
                q = q + 1
                If MemGetByte(q) = 43 Then
                    q = q + 1
                ElseIf MemGetByte(q) = 45 Then
                    esign = -1
                    q = q + 1
                End If
                If crt_isdigit(MemGetByte(q)) Then
                    Do While crt_isdigit(MemGetByte(q))
                        If ev < 100000 Then ev = ev * 10 + (MemGetByte(q) - 48)
                        q = q + 1
                    Loop
                Else
                    q = qSave
                End If
            End If
            d = mant * Pow2D(esign * ev)
            p = q
            If neg Then d = -d
            GoTo HaveNumber
        End If
    End If

    ' Decimal floating point
    numStart = p
    anyDigits = False
    Do While crt_isdigit(MemGetByte(p))
        p = p + 1
        anyDigits = True
    Loop
    If MemGetByte(p) = 46 Then
        p = p + 1
        Do While crt_isdigit(MemGetByte(p))
            p = p + 1
            anyDigits = True
        Loop
    End If
    If Not anyDigits Then GoTo NoNumber

    If MemGetByte(p) = 101 Or MemGetByte(p) = 69 Then
        qSave = p
        p = p + 1
        If MemGetByte(p) = 43 Or MemGetByte(p) = 45 Then p = p + 1
        If crt_isdigit(MemGetByte(p)) Then
            Do While crt_isdigit(MemGetByte(p))
                p = p + 1
            Loop
        Else
            p = qSave
        End If
    End If

    d = ParseDecimalText(AnsiRangeToString(numStart, p - numStart))
    If neg Then d = -d

HaveNumber:
    If endptr <> 0 Then MemPutLong endptr, p
    crt_strtod = d
    Exit Function

NoNumber:
    If endptr <> 0 Then MemPutLong endptr, start
    crt_strtod = 0#
End Function

' C strtoul with base 0/2..36. Returns the 32-bit unsigned pattern in a Long.
Public Function crt_strtoul(ByVal s As Long, ByVal endptr As Long, ByVal base As Long) As Long
    Dim p As Long
    Dim start As Long
    Dim c As Long
    Dim neg As Boolean
    Dim anyDigits As Boolean
    Dim v As Long
    Dim digit As Long

    start = s
    p = s
    Do While crt_isspace(MemGetByte(p))
        p = p + 1
    Loop
    c = MemGetByte(p)
    If c = 43 Or c = 45 Then
        neg = (c = 45)
        p = p + 1
    End If

    If base = 0 Then
        If MemGetByte(p) = 48 Then
            If MemGetByte(p + 1) = 120 Or MemGetByte(p + 1) = 88 Then
                base = 16
                p = p + 2
            Else
                base = 8
                p = p + 1
            End If
        Else
            base = 10
        End If
    ElseIf base = 16 Then
        If MemGetByte(p) = 48 Then
            If MemGetByte(p + 1) = 120 Or MemGetByte(p + 1) = 88 Then p = p + 2
        End If
    End If

    v = 0
    anyDigits = False
    Do
        digit = DigitVal(MemGetByte(p))
        If digit < 0 Or digit >= base Then Exit Do
        v = v * base + digit
        anyDigits = True
        p = p + 1
    Loop

    If Not anyDigits Then
        If endptr <> 0 Then MemPutLong endptr, start
        crt_strtoul = 0
        Exit Function
    End If

    If neg Then v = -v
    If endptr <> 0 Then MemPutLong endptr, p
    crt_strtoul = v
End Function

Public Function crt_atoi(ByVal p As Long) As Long
    crt_atoi = CLng(crt_strtod(p, 0))
End Function

'--- formatting -----------------------------------------------------------------
' These cover every l_sprintf use in Lua: exactly one value, format in fmt.
Public Function crt_sprintf_i4(ByVal buf As Long, ByVal fmt As Long, ByVal v As Long) As Long
    Dim vtypes(0 To 2) As Integer
    Dim vals(0 To 2) As LuaVariantArg
    Dim res As LuaVariantArg
    vals(0).vt = VT_I4: vals(0).lo = buf
    vals(1).vt = VT_I4: vals(1).lo = fmt
    vals(2).vt = VT_I4: vals(2).lo = v
    DispCallV m_pfn_sprintf, CC_CDECL, VT_I4, 3, vtypes, vals, res
    crt_sprintf_i4 = res.lo
End Function

Public Function crt_sprintf_ptr(ByVal buf As Long, ByVal fmt As Long, ByVal v As Long) As Long
    crt_sprintf_ptr = crt_sprintf_i4(buf, fmt, v)
End Function

' The port binds msvcrt.dll, whose %e/%g prints a 3-digit exponent (e+018).
' The reference 64-bit LUA.DLL is built with the UCRT, which follows C99 and
' prints at least two digits (e+18). Normalise to the latter.
Private Function FixExponent(ByVal buf As Long, ByVal n As Long) As Long
    Dim idx As Long
    Dim dst As Long
    Dim codeCh As Long
    Dim signCh As Long
    Dim firstPos As Long
    Dim nDigits As Long

    If n <= 0 Then
        FixExponent = n
        Exit Function
    End If
    For idx = 0 To n - 1
        codeCh = MemGetByte(buf + idx)
        If codeCh = Asc("e") Or codeCh = Asc("E") Then
            If idx + 3 < n Then
                signCh = MemGetByte(buf + idx + 1)
                If signCh = Asc("+") Or signCh = Asc("-") Then
                    firstPos = idx + 2
                    nDigits = n - firstPos
                    Do While nDigits > 2 And MemGetByte(buf + firstPos) = Asc("0")
                        For dst = firstPos To n - 1
                            MemPutByte buf + dst, MemGetByte(buf + dst + 1)
                        Next dst
                        n = n - 1
                        nDigits = nDigits - 1
                    Loop
                End If
            End If
            Exit For
        End If
    Next idx
    FixExponent = n
End Function

Public Function crt_sprintf_r8(ByVal buf As Long, ByVal fmt As Long, ByVal v As Double) As Long
    Dim vtypes(0 To 2) As Integer
    Dim vals(0 To 2) As LuaVariantArg
    Dim res As LuaVariantArg
    vals(0).vt = VT_I4: vals(0).lo = buf
    vals(1).vt = VT_I4: vals(1).lo = fmt
    vals(2).vt = VT_R8
    MemPutDouble VarPtr(vals(2)) + 8, v
    DispCallV m_pfn_sprintf, CC_CDECL, VT_I4, 3, vtypes, vals, res
    crt_sprintf_r8 = FixExponent(buf, res.lo)
End Function

Public Function crt_snprintf_i4(ByVal buf As Long, ByVal sz As Long, ByVal fmt As Long, ByVal v As Long) As Long
    Dim vtypes(0 To 3) As Integer
    Dim vals(0 To 3) As LuaVariantArg
    Dim res As LuaVariantArg
    If m_pfn_snprintf = 0 Then
        crt_snprintf_i4 = crt_sprintf_i4(buf, fmt, v)
        If sz > 0 Then MemPutByte buf + sz - 1, 0
        Exit Function
    End If
    vals(0).vt = VT_I4: vals(0).lo = buf
    vals(1).vt = VT_I4: vals(1).lo = sz
    vals(2).vt = VT_I4: vals(2).lo = fmt
    vals(3).vt = VT_I4: vals(3).lo = v
    DispCallV m_pfn_snprintf, CC_CDECL, VT_I4, 4, vtypes, vals, res
    ' Legacy _snprintf does not terminate a truncated result.
    If Not m_snprintfC99 And sz > 0 Then MemPutByte buf + sz - 1, 0
    crt_snprintf_i4 = res.lo
End Function

Public Function crt_snprintf_r8(ByVal buf As Long, ByVal sz As Long, ByVal fmt As Long, ByVal v As Double) As Long
    Dim vtypes(0 To 3) As Integer
    Dim vals(0 To 3) As LuaVariantArg
    Dim res As LuaVariantArg
    Dim n As Long
    If m_pfn_snprintf = 0 Then
        crt_snprintf_r8 = crt_sprintf_r8(buf, fmt, v)
        If sz > 0 Then MemPutByte buf + sz - 1, 0
        Exit Function
    End If
    vals(0).vt = VT_I4: vals(0).lo = buf
    vals(1).vt = VT_I4: vals(1).lo = sz
    vals(2).vt = VT_I4: vals(2).lo = fmt
    vals(3).vt = VT_R8
    MemPutDouble VarPtr(vals(3)) + 8, v
    DispCallV m_pfn_snprintf, CC_CDECL, VT_I4, 4, vtypes, vals, res
    If Not m_snprintfC99 And sz > 0 Then MemPutByte buf + sz - 1, 0
    n = res.lo
    If sz > 0 And n >= sz Then n = sz - 1
    crt_snprintf_r8 = FixExponent(buf, n)
End Function

'--- C arithmetic semantics for lua_Number ------------------------------------
' VB6 raises "Overflow" where C produces infinity, and raises "Division by
' zero" where C produces inf/nan. These helpers restore the C result and keep
' the sign rules of IEEE-754.
Private Function IsNegZero(ByVal x As Double) As Boolean
    If x <> 0# Then Exit Function
    IsNegZero = ((MemGetLong(VarPtr(x) + 4) And &H80000000) <> 0)
End Function

Public Function l_add(ByVal a As Double, ByVal b As Double) As Double
    If IsNaNValue(a) Then
        l_add = a
        Exit Function
    ElseIf IsNaNValue(b) Then
        l_add = b
        Exit Function
    ElseIf IsInfValue(a) Then
        If IsInfValue(b) And ((a < 0#) <> (b < 0#)) Then
            l_add = MakeNaN()            ' inf + -inf
        Else
            l_add = a
        End If
        Exit Function
    ElseIf IsInfValue(b) Then
        l_add = b
        Exit Function
    End If
    On Error GoTo Over
    l_add = a + b
    Exit Function
Over:
    Err.Clear
    If a < 0# Then l_add = -MakeInf() Else l_add = MakeInf()
End Function

Public Function l_sub(ByVal a As Double, ByVal b As Double) As Double
    l_sub = l_add(a, l_unm(b))
End Function

Public Function l_mul(ByVal a As Double, ByVal b As Double) As Double
    Dim neg As Boolean

    If IsNaNValue(a) Then
        l_mul = a
        Exit Function
    ElseIf IsNaNValue(b) Then
        l_mul = b
        Exit Function
    End If
    neg = ((a < 0#) Xor (b < 0#))
    If IsInfValue(a) Or IsInfValue(b) Then
        If a = 0# Or b = 0# Then
            l_mul = MakeNaN()            ' inf * 0
        ElseIf neg Then
            l_mul = -MakeInf()
        Else
            l_mul = MakeInf()
        End If
        Exit Function
    End If
    On Error GoTo Over
    l_mul = a * b
    Exit Function
Over:
    Err.Clear
    If neg Then l_mul = -MakeInf() Else l_mul = MakeInf()
End Function

Public Function l_div(ByVal a As Double, ByVal b As Double) As Double
    Dim neg As Boolean

    If IsNaNValue(a) Then
        l_div = a
        Exit Function
    ElseIf IsNaNValue(b) Then
        l_div = b
        Exit Function
    End If
    If IsInfValue(a) Then
        If IsInfValue(b) Then              ' inf / inf
            l_div = MakeNaN()
        ElseIf (a < 0#) Xor (b < 0#) Then
            l_div = -MakeInf()
        Else
            l_div = MakeInf()
        End If
        Exit Function
    ElseIf IsInfValue(b) Then              ' finite / inf -> signed zero
        If (a < 0#) Xor (b < 0#) Then
            l_div = MakeDoubleBits(0, &H80000000)
        Else
            l_div = 0#
        End If
        Exit Function
    End If
    If b = 0# Then
        If a = 0# Then
            l_div = MakeNaN()
        Else
            neg = (a < 0#)
            If IsNegZero(b) Then neg = Not neg
            If neg Then l_div = -MakeInf() Else l_div = MakeInf()
        End If
    Else
        On Error GoTo Over
        l_div = a / b
        Exit Function
Over:
        Err.Clear
        neg = ((a < 0#) Xor (b < 0#))
        If neg Then l_div = -MakeInf() Else l_div = MakeInf()
    End If
End Function

' IEEE-754 ordered comparisons. VB6 raises error 6 (Overflow) when an operand
' is NaN and reports NaN = NaN as true; C returns false for every ordered
' comparison and for equality with an unordered operand.
Public Function l_lt(ByVal a As Double, ByVal b As Double) As Boolean
    If IsNaNValue(a) Or IsNaNValue(b) Then Exit Function
    l_lt = (a < b)
End Function

Public Function l_le(ByVal a As Double, ByVal b As Double) As Boolean
    If IsNaNValue(a) Or IsNaNValue(b) Then Exit Function
    l_le = (a <= b)
End Function

Public Function l_eq(ByVal a As Double, ByVal b As Double) As Boolean
    If IsNaNValue(a) Or IsNaNValue(b) Then Exit Function
    l_eq = (a = b)
End Function

' luai_numunm: -(a). VB6's unary minus rejects NaN, so flip the sign bit
' directly in that case.
Public Function l_unm(ByVal x As Double) As Double
    If IsNaNValue(x) Then
        l_unm = MakeDoubleBits(MemGetLong(VarPtr(x)), _
                               MemGetLong(VarPtr(x) + 4) Xor &H80000000)
    Else
        l_unm = -x
    End If
End Function

'--- math (C semantics; l_mathop replacements) ---------------------------------
Public Function l_floor(ByVal x As Double) As Double
    If IsNaNValue(x) Or IsInfValue(x) Then
        l_floor = x
    Else
        l_floor = Int(x)          ' VB6 Int is floor for negative values
    End If
End Function

Public Function l_ceil(ByVal x As Double) As Double
    If IsNaNValue(x) Or IsInfValue(x) Then
        l_ceil = x
    Else
        l_ceil = -Int(-x)
    End If
End Function

Public Function l_fabs(ByVal x As Double) As Double
    If IsNaNValue(x) Then
        l_fabs = x
    Else
        l_fabs = Abs(x)
    End If
End Function

Public Function l_fmod(ByVal x As Double, ByVal y As Double) As Double
    If IsNaNValue(x) Or IsNaNValue(y) Then
        l_fmod = MakeNaN()
    ElseIf IsInfValue(x) Or y = 0# Then
        l_fmod = MakeNaN()
    ElseIf IsInfValue(y) Then
        l_fmod = x
    Else
        On Error GoTo Bad
        l_fmod = x - Fix(l_div(x, y)) * y
        Exit Function
Bad:
        Err.Clear
        l_fmod = MakeNaN()
    End If
End Function

Public Function l_pow(ByVal x As Double, ByVal y As Double) As Double
    On Error GoTo Bad
    l_pow = x ^ y
    Exit Function
Bad:
    Err.Clear
    If Not IsNaNValue(x) Then
        If x = 0# And y < 0# Then
            l_pow = MakeInf()
            Exit Function
        End If
    End If
    l_pow = MakeNaN()
End Function

Public Function l_sqrt(ByVal x As Double) As Double
    If IsNaNValue(x) Then
        l_sqrt = x
    ElseIf x < 0# Then
        l_sqrt = MakeNaN()
    ElseIf IsInfValue(x) Then
        l_sqrt = x
    Else
        l_sqrt = Sqr(x)
    End If
End Function

Public Function l_exp(ByVal x As Double) As Double
    If IsNaNValue(x) Then
        l_exp = x
        Exit Function
    ElseIf IsInfValue(x) Then
        If x < 0# Then l_exp = 0# Else l_exp = MakeInf()
        Exit Function
    End If
    On Error GoTo Over
    l_exp = Exp(x)
    Exit Function
Over:
    Err.Clear
    If x < 0# Then l_exp = 0# Else l_exp = MakeInf()
End Function

Public Function l_log(ByVal x As Double) As Double
    If IsNaNValue(x) Then
        l_log = x
    ElseIf x = 0# Then
        l_log = -MakeInf()
    ElseIf x < 0# Then
        l_log = MakeNaN()
    ElseIf IsInfValue(x) Then
        l_log = x
    Else
        l_log = Log(x)
    End If
End Function

Public Function l_log10(ByVal x As Double) As Double
    l_log10 = l_div(l_log(x), Log(10#))
End Function

' C99 log2. Exact powers of two are returned exactly (frexp exposes the
' exponent); other values use the natural-log ratio.
Public Function l_log2(ByVal x As Double) As Double
    Dim e As Long
    Dim m As Double
    If Not IsNaNValue(x) Then
        If x > 0# And Not IsInfValue(x) Then
            m = l_frexp(x, e)
            If m = 0.5 Then
                l_log2 = CDbl(e - 1)
                Exit Function
            End If
        End If
    End If
    l_log2 = l_div(l_log(x), Log(2#))
End Function

Public Function l_sin(ByVal x As Double) As Double
    If IsNaNValue(x) Or IsInfValue(x) Then
        l_sin = MakeNaN()
    Else
        l_sin = Sin(x)
    End If
End Function

Public Function l_cos(ByVal x As Double) As Double
    If IsNaNValue(x) Or IsInfValue(x) Then
        l_cos = MakeNaN()
    Else
        l_cos = Cos(x)
    End If
End Function

Public Function l_tan(ByVal x As Double) As Double
    If IsNaNValue(x) Or IsInfValue(x) Then
        l_tan = MakeNaN()
    Else
        l_tan = Tan(x)
    End If
End Function

Public Function l_atan(ByVal x As Double) As Double
    If IsNaNValue(x) Then
        l_atan = x
    ElseIf IsInfValue(x) Then
        If x < 0# Then l_atan = -Pi() / 2# Else l_atan = Pi() / 2#
    Else
        l_atan = Atn(x)
    End If
End Function

Public Function l_asin(ByVal x As Double) As Double
    If IsNaNValue(x) Then
        l_asin = x
    ElseIf x > 1# Or x < -1# Then
        l_asin = MakeNaN()
    ElseIf x = 1# Then
        l_asin = Pi() / 2#
    ElseIf x = -1# Then
        l_asin = -Pi() / 2#
    Else
        l_asin = Atn(x / Sqr(1# - x * x))
    End If
End Function

Public Function l_acos(ByVal x As Double) As Double
    If IsNaNValue(x) Then
        l_acos = x
    ElseIf x > 1# Or x < -1# Then
        l_acos = MakeNaN()
    ElseIf x = 1# Then
        l_acos = 0#
    ElseIf x = -1# Then
        l_acos = Pi()
    Else
        l_acos = Atn(-x / Sqr(1# - x * x)) + 2# * Atn(1#)
    End If
End Function

Public Function l_atan2(ByVal y As Double, ByVal x As Double) As Double
    If IsNaNValue(x) Or IsNaNValue(y) Then
        l_atan2 = MakeNaN()
    ElseIf x > 0# Then
        l_atan2 = l_atan(l_div(y, x))
    ElseIf x < 0# Then
        If y >= 0# Then
            l_atan2 = l_add(l_atan(l_div(y, x)), Pi())
        Else
            l_atan2 = l_sub(l_atan(l_div(y, x)), Pi())
        End If
    Else
        If y > 0# Then
            l_atan2 = Pi() / 2#
        ElseIf y < 0# Then
            l_atan2 = -Pi() / 2#
        Else
            l_atan2 = 0#
        End If
    End If
End Function

Public Function l_frexp(ByVal x As Double, ByRef e As Long) As Double
    Dim y As Double
    e = 0
    If IsNaNValue(x) Or IsInfValue(x) Then
        l_frexp = x
        Exit Function
    End If
    If x = 0# Then
        l_frexp = x
        Exit Function
    End If
    y = x
    Do While Abs(y) >= 1#
        y = y / 2#
        e = e + 1
    Loop
    Do While Abs(y) < 0.5
        y = y * 2#
        e = e - 1
    Loop
    l_frexp = y
End Function

Public Function l_ldexp(ByVal x As Double, ByVal e As Long) As Double
    Dim y As Double
    If IsNaNValue(x) Or IsInfValue(x) Then
        l_ldexp = x
        Exit Function
    End If
    If e > 2000 Then
        If x = 0# Then l_ldexp = 0# Else l_ldexp = MakeInf()
        Exit Function
    ElseIf e < -2000 Then
        l_ldexp = 0#
        Exit Function
    End If
    y = x
    Do While e > 0
        y = l_mul(y, 2#)
        e = e - 1
    Loop
    Do While e < 0
        y = l_div(y, 2#)
        e = e + 1
    Loop
    l_ldexp = y
End Function

Public Function l_modf(ByVal x As Double, ByRef ipart As Double) As Double
    If IsNaNValue(x) Then
        ipart = x
        l_modf = x
    ElseIf IsInfValue(x) Then
        ipart = x
        l_modf = 0#
    Else
        ipart = Fix(x)
        l_modf = x - ipart
    End If
End Function

' lua_numbertointeger: 1 on success, 0 on failure.
Public Function lua_numbertointeger(ByVal n As Double, ByRef p As Long) As Boolean
    If IsNaNValue(n) Or IsInfValue(n) Then Exit Function
    If n < -2147483648# Or n >= 2147483648# Then Exit Function
    If n <= -2147483648# Then
        p = &H80000000
    Else
        p = CLng(Fix(n))
    End If
    lua_numbertointeger = True
End Function

'--- file I/O (msvcrt) ----------------------------------------------------------
Public Function crt_fopen(ByVal path As Long, ByVal mode As Long) As Long
    If m_pfn_fopen = 0 Then Exit Function
    crt_fopen = CDecl2Int(m_pfn_fopen, path, mode)
End Function

' FILE *freopen(const char *path, const char *mode, FILE *stream)
Public Function crt_freopen(ByVal path As Long, ByVal mode As Long, ByVal f As Long) As Long
    If m_pfn_freopen = 0 Then Exit Function
    crt_freopen = CDecl3Int(m_pfn_freopen, path, mode, f)
End Function

Public Function crt_fclose(ByVal f As Long) As Long
    If m_pfn_fclose = 0 Then Exit Function
    crt_fclose = CDecl1Int(m_pfn_fclose, f)
End Function

Public Function crt_fread(ByVal ptr As Long, ByVal size As Long, ByVal nmemb As Long, ByVal f As Long) As Long
    If m_pfn_fread = 0 Then Exit Function
    crt_fread = CDecl4Int(m_pfn_fread, ptr, size, nmemb, f)
End Function

Public Function crt_fwrite(ByVal ptr As Long, ByVal size As Long, ByVal nmemb As Long, ByVal f As Long) As Long
    If m_pfn_fwrite = 0 Then Exit Function
    crt_fwrite = CDecl4Int(m_pfn_fwrite, ptr, size, nmemb, f)
End Function

Public Function crt_fseek(ByVal f As Long, ByVal offset As Long, ByVal whence As Long) As Long
    If m_pfn_fseek = 0 Then Exit Function
    crt_fseek = CDecl3Int(m_pfn_fseek, f, offset, whence)
End Function

Public Function crt_ftell(ByVal f As Long) As Long
    If m_pfn_ftell = 0 Then Exit Function
    crt_ftell = CDecl1Int(m_pfn_ftell, f)
End Function

Public Function crt_feof(ByVal f As Long) As Long
    If m_pfn_feof = 0 Then Exit Function
    crt_feof = CDecl1Int(m_pfn_feof, f)
End Function

Public Function crt_ferror(ByVal f As Long) As Long
    If m_pfn_ferror = 0 Then Exit Function
    crt_ferror = CDecl1Int(m_pfn_ferror, f)
End Function

Public Function crt_fflush(ByVal f As Long) As Long
    If m_pfn_fflush = 0 Then Exit Function
    crt_fflush = CDecl1Int(m_pfn_fflush, f)
End Function

Public Function crt_setvbuf(ByVal f As Long, ByVal buf As Long, ByVal mode As Long, ByVal size As Long) As Long
    If m_pfn_setvbuf = 0 Then Exit Function
    crt_setvbuf = CDecl4Int(m_pfn_setvbuf, f, buf, mode, size)
End Function

Public Function crt_tmpfile() As Long
    If m_pfn_tmpfile = 0 Then Exit Function
    crt_tmpfile = CDecl0Int(m_pfn_tmpfile)
End Function

Public Function crt_remove(ByVal path As Long) As Long
    If m_pfn_remove = 0 Then Exit Function
    crt_remove = CDecl1Int(m_pfn_remove, path)
End Function

Public Function crt_rename(ByVal oldpath As Long, ByVal newpath As Long) As Long
    If m_pfn_rename = 0 Then Exit Function
    crt_rename = CDecl2Int(m_pfn_rename, oldpath, newpath)
End Function

'--- environment / process ------------------------------------------------------
Public Function crt_getenv(ByVal name As Long) As Long
    If m_pfn_getenv = 0 Then Exit Function
    crt_getenv = CDecl1Int(m_pfn_getenv, name)
End Function

Public Function crt_system(ByVal cmd As Long) As Long
    If m_pfn_system = 0 Then Exit Function
    crt_system = CDecl1Int(m_pfn_system, cmd)
End Function

Public Sub crt_exit(ByVal code As Long)
    ExitProcess code
End Sub

Public Sub crt_abort()
    ExitProcess 3
End Sub

'--- time -----------------------------------------------------------------------
Public Function crt_clock() As Long
    If m_pfn_clock = 0 Then Exit Function
    crt_clock = CDecl0Int(m_pfn_clock)
End Function

Public Function crt_time(ByVal p As Long) As Long
    If m_pfn_time = 0 Then Exit Function
    crt_time = CDecl1Int(m_pfn_time, p)
End Function

Public Function crt_difftime(ByVal time1 As Long, ByVal time0 As Long) As Double
    crt_difftime = CDbl(time1) - CDbl(time0)
End Function

Public Function crt_localtime(ByVal p As Long) As Long
    If m_pfn_localtime = 0 Then Exit Function
    crt_localtime = CDecl1Int(m_pfn_localtime, p)
End Function

Public Function crt_gmtime(ByVal p As Long) As Long
    If m_pfn_gmtime = 0 Then Exit Function
    crt_gmtime = CDecl1Int(m_pfn_gmtime, p)
End Function

Public Function crt_mktime(ByVal ptm As Long) As Long
    If m_pfn_mktime = 0 Then Exit Function
    crt_mktime = CDecl1Int(m_pfn_mktime, ptm)
End Function

Public Function crt_strftime(ByVal buf As Long, ByVal maxsize As Long, ByVal fmt As Long, ByVal ptm As Long) As Long
    If m_pfn_strftime = 0 Then Exit Function
    crt_strftime = CDecl4Int(m_pfn_strftime, buf, maxsize, fmt, ptm)
End Function

Public Function crt_setlocale(ByVal category As Long, ByVal locale As Long) As Long
    If m_pfn_setlocale = 0 Then Exit Function
    crt_setlocale = CDecl2Int(m_pfn_setlocale, category, locale)
End Function

' char *tmpnam(char *buf)
Public Function crt_tmpnam(ByVal buf As Long) As Long
    If m_pfn_tmpnam = 0 Then Exit Function
    crt_tmpnam = CDecl1Int(m_pfn_tmpnam, buf)
End Function

'--- character-level stream access ---------------------------------------------

' FILE *_popen(const char *cmd, const char *mode) / int _pclose(FILE *f)
Public Function crt_popen(ByVal cmd As Long, ByVal mode As Long) As Long
    If m_pfn_popen = 0 Then Exit Function
    crt_popen = CDecl2Int(m_pfn_popen, cmd, mode)
End Function

Public Function crt_pclose(ByVal f As Long) As Long
    If m_pfn_pclose = 0 Then Exit Function
    crt_pclose = CDecl1Int(m_pfn_pclose, f)
End Function

' int getc(FILE *f) / int ungetc(int c, FILE *f)
Public Function crt_getc(ByVal f As Long) As Long
    If m_pfn_getc = 0 Then Exit Function
    crt_getc = CDecl1Int(m_pfn_getc, f)
End Function

Public Function crt_ungetc(ByVal c As Long, ByVal f As Long) As Long
    If m_pfn_ungetc = 0 Then Exit Function
    crt_ungetc = CDecl2Int(m_pfn_ungetc, c, f)
End Function

' void clearerr(FILE *f)
Public Sub crt_clearerr(ByVal f As Long)
    If m_pfn_clearerr <> 0 Then Call CallP1Void(m_pfn_clearerr, f)
End Sub

' int _fileno(FILE *f)
Public Function crt_fileno(ByVal f As Long) As Long
    If m_pfn_fileno = 0 Then Exit Function
    crt_fileno = CDecl1Int(m_pfn_fileno, f)
End Function

' FILE *__iob_func(void), then classic MSVCRT FILE layout (32 bytes,
' _file at offset 16) to locate stdin/stdout/stderr.
Private Sub ProbeStdStreams()
    Dim base As Long
    Dim stride As Long
    Dim k As Long
    Dim p As Long
    Dim ok As Boolean

    m_stdReady = True
    If m_pfn_iob = 0 Then Exit Sub
    base = CDecl0Int(m_pfn_iob)
    If base = 0 Then Exit Sub
    For stride = 20 To 64 Step 4
        ok = True
        For k = 0 To 2
            If MemGetLong(base + stride * k + 16) <> k Then ok = False
        Next k
        If ok Then
            For k = 0 To 2
                p = base + stride * k
                If m_pfn_fileno <> 0 Then
                    If CDecl1Int(m_pfn_fileno, p) <> k Then ok = False
                End If
            Next k
            If ok Then
                m_stdFiles(0) = base
                m_stdFiles(1) = base + stride
                m_stdFiles(2) = base + 2 * stride
                Exit Sub
            End If
        End If
    Next stride
    ' No usable CRT stream (typical for a GUI-subsystem process): build safe
    ' handles so the io library never receives NULL.
    Dim mr As Long
    Dim mw As Long
    Dim nmIn As Long
    Dim nmOut As Long
    mr = AllocCStringA("r")
    mw = AllocCStringA("w")
    nmIn = AllocCStringA("CONIN$")
    nmOut = AllocCStringA("CONOUT$")
    m_stdFiles(0) = crt_fopen(nmIn, mr)
    m_stdFiles(1) = crt_fopen(nmOut, mw)
    m_stdFiles(2) = crt_fopen(nmOut, mw)
    MemFree mr
    MemFree mw
    MemFree nmIn
    MemFree nmOut
    If m_stdFiles(0) = 0 Then m_stdFiles(0) = crt_tmpfile()
    If m_stdFiles(1) = 0 Then m_stdFiles(1) = crt_tmpfile()
    If m_stdFiles(2) = 0 Then m_stdFiles(2) = crt_tmpfile()
End Sub

' which: 0 = stdin, 1 = stdout, 2 = stderr
Public Function crt_stdstream(ByVal which As Long) As Long
    If Not m_stdReady Then ProbeStdStreams
    crt_stdstream = m_stdFiles(which)
End Function

' Read one line into a raw buffer; returns the buffer pointer or 0 at EOF.
Public Function crt_getline(ByVal buf As Long, ByVal size As Long, ByVal f As Long) As Long
    Dim i As Long
    Dim c As Long
    Do While i < size - 1
        c = crt_getc(f)
        If c = -1 Then Exit Do
        MemPutByte buf + i, c
        i = i + 1
        If c = 10 Then Exit Do
    Loop
    MemPutByte buf + i, 0
    If i = 0 Then crt_getline = 0 Else crt_getline = buf
End Function

' Write a NUL-terminated C string to stderr (used by the debug library).
Public Sub crt_write_stderr(ByVal p As Long)
    Dim f As Long
    Dim n As Long
    If p = 0 Then Exit Sub
    f = crt_stdstream(2)
    If f = 0 Then Exit Sub
    n = crt_strlen(p)
    If n > 0 Then crt_fwrite p, 1, n, f
    crt_fflush f
End Sub

' void cdecl function with one 32-bit argument
Private Sub CallP1Void(ByVal pfn As Long, ByVal a1 As Long)
    Dim vt(0 To 1) As Integer
    Dim va(0 To 1) As LuaVariantArg
    Dim res As LuaVariantArg
    vt(0) = VT_I4
    va(0).vt = VT_I4
    va(0).lo = a1
    res.vt = VT_EMPTY
    DispCallV pfn, CC_CDECL, VT_EMPTY, 1, vt, va, res
End Sub

'--- internal helpers -----------------------------------------------------------
Private Function HexVal(ByVal c As Long) As Long
    If c >= 48 And c <= 57 Then
        HexVal = c - 48
    ElseIf c >= 65 And c <= 70 Then
        HexVal = c - 65 + 10
    ElseIf c >= 97 And c <= 102 Then
        HexVal = c - 97 + 10
    Else
        HexVal = -1
    End If
End Function

Private Function DigitVal(ByVal c As Long) As Long
    If c >= 48 And c <= 57 Then
        DigitVal = c - 48
    ElseIf c >= 65 And c <= 90 Then
        DigitVal = c - 65 + 10
    ElseIf c >= 97 And c <= 122 Then
        DigitVal = c - 97 + 10
    Else
        DigitVal = -1
    End If
End Function

Private Function MatchWordCI(ByVal p As Long, ByVal w As String) As Boolean
    Dim i As Long
    Dim c As Long
    Dim wc As Long
    For i = 1 To Len(w)
        c = MemGetByte(p + i - 1)
        If c >= 65 And c <= 90 Then c = c + 32
        wc = Asc(Mid$(w, i, 1))
        If wc >= 65 And wc <= 90 Then wc = wc + 32
        If c <> wc Then Exit Function
    Next i
    MatchWordCI = True
End Function

Private Function AnsiRangeToString(ByVal p As Long, ByVal n As Long) As String
    Dim b() As Byte
    If n <= 0 Then Exit Function
    ReDim b(0 To n - 1)
    MemCopy VarPtr(b(0)), p, n
    AnsiRangeToString = StrConv(b, vbUnicode)
End Function

Private Function ParseDecimalText(ByVal s As String) As Double
    Dim d As Double
    On Error GoTo Over
    d = Val(s)
    ParseDecimalText = d
    Exit Function
Over:
    Err.Clear
    ParseDecimalText = 1.7976931348623157E+308
End Function

Public Function MakeDoubleBits(ByVal lo As Long, ByVal hi As Long) As Double
    Dim d As Double
    MemPutLong VarPtr(d), lo
    MemPutLong VarPtr(d) + 4, hi
    MakeDoubleBits = d
End Function

Public Function MakeInf() As Double
    MakeInf = MakeDoubleBits(0, &H7FF00000)
End Function

Public Function MakeNaN() As Double
    MakeNaN = MakeDoubleBits(0, &H7FF80000)
End Function

Public Function IsNaNValue(ByVal x As Double) As Boolean
    ' Do not use "x <> x": VB6's floating-point comparison treats unordered
    ' (NaN) operands as equal, so that test always returns False here.
    Dim hi As Long
    Dim lo As Long
    hi = MemGetLong(VarPtr(x) + 4)
    lo = MemGetLong(VarPtr(x))
    IsNaNValue = (((hi And &H7FFFFFFF) > &H7FF00000) Or _
                 (((hi And &H7FFFFFFF) = &H7FF00000) And (lo <> 0)))
End Function

Public Function IsInfValue(ByVal x As Double) As Boolean
    Dim hi As Long
    Dim lo As Long
    hi = MemGetLong(VarPtr(x) + 4)
    lo = MemGetLong(VarPtr(x))
    IsInfValue = (((hi And &H7FFFFFFF) = &H7FF00000) And (lo = 0))
End Function

Public Function Pi() As Double
    Pi = 4# * Atn(1#)
End Function

Private Function Pow2D(ByVal e As Long) As Double
    On Error GoTo Over
    If e > 1023 Then GoTo Over
    Pow2D = 2# ^ e
    Exit Function
Over:
    Err.Clear
    Pow2D = MakeInf()
End Function

' 64-bit integer printf: the value is passed as VT_I8 (lo/hi at offset 8 of the
' VARIANT-like LuaVariantArg). The format string uses %I64d / %I64x etc.
Public Function crt_sprintf_i8(ByVal buf As Long, ByVal fmt As Long, ByVal v As Currency) As Long
    Dim vtypes(0 To 2) As Integer
    Dim vals(0 To 2) As LuaVariantArg
    Dim res As LuaVariantArg
    vals(0).vt = VT_I4: vals(0).lo = buf
    vals(1).vt = VT_I4: vals(1).lo = fmt
    vals(2).vt = VT_I8
    MemPutLong VarPtr(vals(2)) + 8, I64Lo(v)
    MemPutLong VarPtr(vals(2)) + 12, I64Hi(v)
    DispCallV m_pfn_sprintf, CC_CDECL, VT_I4, 3, vtypes, vals, res
    crt_sprintf_i8 = res.lo
End Function

Public Function crt_snprintf_i8(ByVal buf As Long, ByVal sz As Long, ByVal fmt As Long, ByVal v As Currency) As Long
    Dim vtypes(0 To 3) As Integer
    Dim vals(0 To 3) As LuaVariantArg
    Dim res As LuaVariantArg
    If m_pfn_snprintf = 0 Then
        crt_snprintf_i8 = crt_sprintf_i8(buf, fmt, v)
        If sz > 0 Then MemPutByte buf + sz - 1, 0
        Exit Function
    End If
    vals(0).vt = VT_I4: vals(0).lo = buf
    vals(1).vt = VT_I4: vals(1).lo = sz
    vals(2).vt = VT_I4: vals(2).lo = fmt
    vals(3).vt = VT_I8
    MemPutLong VarPtr(vals(3)) + 8, I64Lo(v)
    MemPutLong VarPtr(vals(3)) + 12, I64Hi(v)
    DispCallV m_pfn_snprintf, CC_CDECL, VT_I4, 4, vtypes, vals, res
    If Not m_snprintfC99 And sz > 0 Then MemPutByte buf + sz - 1, 0
    crt_snprintf_i8 = res.lo
End Function
