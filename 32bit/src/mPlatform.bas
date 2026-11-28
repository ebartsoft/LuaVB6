Attribute VB_Name = "mPlatform"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Platform layer: process heap, raw memory access, unsigned 32-bit helpers,
' ANSI/byte-string helpers.
'
' Everything is addressed by a VB6 Long containing a 32-bit pointer. The
' process is Win32/x86, so Long is exactly pointer-sized. Never pass a VB6
' String where a Lua byte string is expected: use the raw pointer + length.
'
' CopyMemory is declared with ByVal Long parameters, so every call must pass
' an explicit address (ByVal VarPtr(x)) for any non-pointer argument. Passing
' a variable directly would pass its value as an address.
'===============================================================================
Option Explicit

'--- arithmetic build switch ----------------------------------------------------
' WRAP32 = 1 uses VB6's own +, - and * for 32-bit wrapping arithmetic. It is
' only valid when integer overflow checks are removed (OverflowCheck=-1), as
' in the release projects. The IDE always runs p-code and still raises on
' overflow, so set this to 0 before pressing F5. The self-test reports
' "w32: fast arithmetic enabled" so a non-release build is visible.
#Const WRAP32 = 1

'--- Win32 imports --------------------------------------------------------------
Private Declare Function GetProcessHeap Lib "kernel32" () As Long
Private Declare Function HeapAlloc Lib "kernel32" (ByVal hHeap As Long, ByVal dwFlags As Long, ByVal dwBytes As Long) As Long
Private Declare Function HeapReAlloc Lib "kernel32" (ByVal hHeap As Long, ByVal dwFlags As Long, ByVal lpMem As Long, ByVal dwBytes As Long) As Long
Private Declare Function HeapFree Lib "kernel32" (ByVal hHeap As Long, ByVal dwFlags As Long, ByVal lpMem As Long) As Long
Private Declare Function HeapSize Lib "kernel32" (ByVal hHeap As Long, ByVal dwFlags As Long, ByVal lpMem As Long) As Long
Private Declare Function lstrlenA Lib "kernel32" (ByVal lpString As Long) As Long

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As Long, ByVal Source As Long, ByVal Length As Long)
Private Declare Sub ZeroMemory Lib "kernel32" Alias "RtlZeroMemory" (ByVal Destination As Long, ByVal Length As Long)
Private Declare Sub FillMemory Lib "kernel32" Alias "RtlFillMemory" (ByVal Destination As Long, ByVal Length As Long, ByVal Fill As Byte)

Private Declare Function CreateFileA Lib "kernel32" (ByVal lpFileName As String, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As Long, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As Long) As Long
Private Declare Function SetFilePointer Lib "kernel32" (ByVal hFile As Long, ByVal lDistanceToMove As Long, ByVal lpDistanceToMoveHigh As Long, ByVal dwMoveMethod As Long) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As Long, ByRef lpBuffer As Byte, ByVal nNumberOfBytesToWrite As Long, ByRef lpNumberOfBytesWritten As Long, ByVal lpOverlapped As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long

Private Const HEAP_NO_SERIALIZE As Long = &H1
Private Const HEAP_ZERO_MEMORY As Long = &H8

'--- heap -----------------------------------------------------------------------
Private m_hHeap As Long

Private Sub EnsureHeap()
    If m_hHeap = 0 Then m_hHeap = GetProcessHeap()
End Sub

Public Function MemAlloc(ByVal nBytes As Long) As Long
    If nBytes <= 0 Then Exit Function
    EnsureHeap
    MemAlloc = HeapAlloc(m_hHeap, 0, nBytes)
End Function

Public Function MemAllocZero(ByVal nBytes As Long) As Long
    If nBytes <= 0 Then Exit Function
    EnsureHeap
    MemAllocZero = HeapAlloc(m_hHeap, HEAP_ZERO_MEMORY, nBytes)
End Function

Public Function MemRealloc(ByVal p As Long, ByVal nBytes As Long) As Long
    If nBytes <= 0 Then
        MemFree p
        MemRealloc = 0
        Exit Function
    End If
    EnsureHeap
    If p = 0 Then
        MemRealloc = HeapAlloc(m_hHeap, 0, nBytes)
    Else
        MemRealloc = HeapReAlloc(m_hHeap, 0, p, nBytes)
    End If
End Function

Public Sub MemFree(ByVal p As Long)
    If p = 0 Then Exit Sub
    EnsureHeap
    HeapFree m_hHeap, 0, p
End Sub

Public Function MemSize(ByVal p As Long) As Long
    If p = 0 Then
        MemSize = 0
        Exit Function
    End If
    EnsureHeap
    MemSize = HeapSize(m_hHeap, 0, p)
End Function

'--- raw block operations -------------------------------------------------------
Public Sub MemCopy(ByVal dst As Long, ByVal src As Long, ByVal nBytes As Long)
    If nBytes <= 0 Then Exit Sub
    CopyMemory ByVal dst, ByVal src, nBytes
End Sub

' RtlMoveMemory has memmove semantics (handles overlap).
Public Sub MemMove(ByVal dst As Long, ByVal src As Long, ByVal nBytes As Long)
    If nBytes <= 0 Then Exit Sub
    CopyMemory ByVal dst, ByVal src, nBytes
End Sub

Public Sub MemZero(ByVal p As Long, ByVal nBytes As Long)
    If p = 0 Or nBytes <= 0 Then Exit Sub
    ZeroMemory ByVal p, nBytes
End Sub

Public Sub MemFill(ByVal p As Long, ByVal value As Long, ByVal nBytes As Long)
    Dim b As Byte
    If p = 0 Or nBytes <= 0 Then Exit Sub
    b = value And &HFF
    FillMemory ByVal p, nBytes, b
End Sub

Public Function MemCmp(ByVal a As Long, ByVal b As Long, ByVal nBytes As Long) As Long
    Dim i As Long
    Dim ca As Long
    Dim cb As Long
    If nBytes <= 0 Then
        MemCmp = 0
        Exit Function
    End If
    For i = 0 To nBytes - 1
        ca = MemGetByte(a + i)
        cb = MemGetByte(b + i)
        If ca < cb Then
            MemCmp = -1
            Exit Function
        ElseIf ca > cb Then
            MemCmp = 1
            Exit Function
        End If
    Next i
    MemCmp = 0
End Function

Public Function MemEqual(ByVal a As Long, ByVal b As Long, ByVal nBytes As Long) As Boolean
    MemEqual = (MemCmp(a, b, nBytes) = 0)
End Function

Public Function MemChr(ByVal p As Long, ByVal value As Long, ByVal nBytes As Long) As Long
    Dim i As Long
    Dim b As Byte
    If p = 0 Or nBytes <= 0 Then Exit Function
    b = value And &HFF
    For i = 0 To nBytes - 1
        If MemGetByte(p + i) = b Then
            MemChr = p + i
            Exit Function
        End If
    Next i
    MemChr = 0
End Function

'--- typed scalar access --------------------------------------------------------
Public Function MemGetByte(ByVal p As Long) As Long
    Dim b As Byte
    If p = 0 Then Exit Function
    CopyMemory ByVal VarPtr(b), ByVal p, 1
    MemGetByte = b
End Function

Public Function MemGetSByte(ByVal p As Long) As Long
    Dim b As Byte
    If p = 0 Then Exit Function
    CopyMemory ByVal VarPtr(b), ByVal p, 1
    If b >= 128 Then
        MemGetSByte = CLng(b) - 256
    Else
        MemGetSByte = b
    End If
End Function

Public Function MemGetShort(ByVal p As Long) As Long
    Dim i As Integer
    If p = 0 Then Exit Function
    CopyMemory ByVal VarPtr(i), ByVal p, 2
    MemGetShort = i
End Function

Public Function MemGetUShort(ByVal p As Long) As Long
    MemGetUShort = MemGetShort(p) And &HFFFF&
End Function

Public Function MemGetLong(ByVal p As Long) As Long
    Dim v As Long
    If p = 0 Then Exit Function
    CopyMemory ByVal VarPtr(v), ByVal p, 4
    MemGetLong = v
End Function

Public Function MemGetSingle(ByVal p As Long) As Single
    Dim f As Single
    If p = 0 Then Exit Function
    CopyMemory ByVal VarPtr(f), ByVal p, 4
    MemGetSingle = f
End Function

Public Function MemGetDouble(ByVal p As Long) As Double
    Dim d As Double
    If p = 0 Then Exit Function
    CopyMemory ByVal VarPtr(d), ByVal p, 8
    MemGetDouble = d
End Function

Public Sub MemPutByte(ByVal p As Long, ByVal v As Long)
    Dim b As Byte
    If p = 0 Then Exit Sub
    b = v And &HFF
    CopyMemory ByVal p, ByVal VarPtr(b), 1
End Sub

Public Sub MemPutSByte(ByVal p As Long, ByVal v As Long)
    MemPutByte p, v
End Sub

Public Sub MemPutShort(ByVal p As Long, ByVal v As Long)
    ' Write the low 16 bits as two bytes. Assigning to a VB6 Integer would
    ' raise "Overflow" for values above 32767 even with OverflowCheck=0,
    ' because narrowing conversions are always checked. A logical shift is
    ' required for the high byte: VB6 integer division '\' truncates toward
    ' zero, which is wrong for negative values.
    If p = 0 Then Exit Sub
    MemPutByte p, v And &HFF&
    MemPutByte p + 1, U32Shr(v, 8) And &HFF&
End Sub

Public Sub MemPutUShort(ByVal p As Long, ByVal v As Long)
    MemPutShort p, v
End Sub

Public Sub MemPutLong(ByVal p As Long, ByVal v As Long)
    Dim l As Long
    If p = 0 Then Exit Sub
    l = v
    CopyMemory ByVal p, ByVal VarPtr(l), 4
End Sub

Public Sub MemPutSingle(ByVal p As Long, ByVal v As Single)
    Dim f As Single
    If p = 0 Then Exit Sub
    f = v
    CopyMemory ByVal p, ByVal VarPtr(f), 4
End Sub

Public Sub MemPutDouble(ByVal p As Long, ByVal v As Double)
    Dim d As Double
    If p = 0 Then Exit Sub
    d = v
    CopyMemory ByVal p, ByVal VarPtr(d), 8
End Sub

'--- pointer arithmetic ---------------------------------------------------------
Public Function PtrAdd(ByVal p As Long, ByVal n As Long) As Long
    PtrAdd = p + n
End Function

Public Function PtrSub(ByVal p As Long, ByVal n As Long) As Long
    PtrSub = p - n
End Function

Public Function PtrDiff(ByVal p As Long, ByVal q As Long) As Long
    PtrDiff = p - q
End Function

Public Function IsPowerOf2(ByVal v As Long) As Boolean
    If v <= 0 Then
        IsPowerOf2 = False
    Else
        IsPowerOf2 = ((v And (v - 1)) = 0)
    End If
End Function

Public Function AlignUp(ByVal v As Long, ByVal align As Long) As Long
    If align <= 1 Then
        AlignUp = v
    Else
        AlignUp = (v + align - 1) And Not (align - 1)
    End If
End Function

'--- 32-bit wrapping integer arithmetic ----------------------------------------
' Lua's lua_Integer is a 32-bit signed type in this profile, and C arithmetic
' wraps on overflow. The *Safe helpers perform the operation in Double and keep
' the low 32 bits, so the result is the same bit pattern C would produce and
' they work even when VB6 overflow checks are enabled.
'
' The release builds remove overflow checks, so VB6's own +, - and * already
' wrap. WRAP32 selects those; the self-test compares both paths over random
' and boundary inputs.
Public Function AddW32Safe(ByVal a As Long, ByVal b As Long) As Long
    AddW32Safe = DoubleToU32(U32ToDouble(a) + U32ToDouble(b))
End Function

Public Function SubW32Safe(ByVal a As Long, ByVal b As Long) As Long
    SubW32Safe = DoubleToU32(U32ToDouble(a) - U32ToDouble(b) + 4294967296#)
End Function

Public Function MulW32Safe(ByVal a As Long, ByVal b As Long) As Long
    Dim a0 As Long
    Dim a1 As Long
    Dim b0 As Long
    Dim b1 As Long
    Dim lo As Double
    Dim cross As Double
    Dim lowCross As Double

    ' Split into 16-bit halves so every intermediate is exact in a Double
    ' (a 32x32 product does not fit in the 53-bit mantissa).
    a0 = a And &HFFFF&
    a1 = U32Shr(a, 16)
    b0 = b And &HFFFF&
    b1 = U32Shr(b, 16)
    lo = CDbl(a0) * CDbl(b0)
    cross = CDbl(a0) * CDbl(b1) + CDbl(a1) * CDbl(b0)
    lowCross = cross - Int(cross / 65536#) * 65536#
    MulW32Safe = DoubleToU32(lo + lowCross * 65536#)
End Function

Public Function NegW32Safe(ByVal a As Long) As Long
    NegW32Safe = DoubleToU32(4294967296# - U32ToDouble(a))
End Function

#If WRAP32 Then
Public Function AddW32(ByVal a As Long, ByVal b As Long) As Long
    AddW32 = a + b
End Function

Public Function SubW32(ByVal a As Long, ByVal b As Long) As Long
    SubW32 = a - b
End Function

Public Function MulW32(ByVal a As Long, ByVal b As Long) As Long
    MulW32 = a * b
End Function

Public Function NegW32(ByVal a As Long) As Long
    NegW32 = 0 - a
End Function
#Else
Public Function AddW32(ByVal a As Long, ByVal b As Long) As Long
    AddW32 = AddW32Safe(a, b)
End Function

Public Function SubW32(ByVal a As Long, ByVal b As Long) As Long
    SubW32 = SubW32Safe(a, b)
End Function

Public Function MulW32(ByVal a As Long, ByVal b As Long) As Long
    MulW32 = MulW32Safe(a, b)
End Function

Public Function NegW32(ByVal a As Long) As Long
    NegW32 = NegW32Safe(a)
End Function
#End If

Public Function LuaFastArith() As Boolean
#If WRAP32 Then
    LuaFastArith = True
#Else
    LuaFastArith = False
#End If
End Function

' Arithmetic shift right (C's signed '>>' on MSVC). VB6's '\' truncates
' towards zero, so fill the vacated high bits explicitly.
Public Function Sar32(ByVal v As Long, ByVal n As Long) As Long
    Dim r As Long
    If n <= 0 Then
        Sar32 = v
    ElseIf n >= 32 Then
        If v < 0 Then Sar32 = -1 Else Sar32 = 0
    Else
        r = U32Shr(v, n)
        If v < 0 Then r = r Or U32Shl(-1, 32 - n)
        Sar32 = r
    End If
End Function

'--- unsigned 32-bit helpers ----------------------------------------------------
' VB6 Long is signed. These helpers implement the C unsigned int operations
' that Lua relies on; ordinary And/Or/Xor already have the right bit pattern.
Public Function U32ToDouble(ByVal v As Long) As Double
    If v < 0 Then
        U32ToDouble = CDbl(v) + 4294967296#
    Else
        U32ToDouble = CDbl(v)
    End If
End Function

Public Function DoubleToU32(ByVal d As Double) As Long
    ' d is expected to be in [0, 2^32); truncate toward zero.
    If d < 0 Then d = 0
    If d >= 4294967296# Then d = d - 4294967296#
    If d >= 2147483648# Then
        DoubleToU32 = CLng(d - 4294967296#)
    Else
        DoubleToU32 = CLng(d)
    End If
End Function

Public Function Pow2(ByVal n As Long) As Long
    Select Case n
        Case 0:  Pow2 = 1
        Case 1:  Pow2 = 2
        Case 2:  Pow2 = 4
        Case 3:  Pow2 = 8
        Case 4:  Pow2 = 16
        Case 5:  Pow2 = 32
        Case 6:  Pow2 = 64
        Case 7:  Pow2 = 128
        Case 8:  Pow2 = 256
        Case 9:  Pow2 = 512
        Case 10: Pow2 = 1024
        Case 11: Pow2 = 2048
        Case 12: Pow2 = 4096
        Case 13: Pow2 = 8192
        Case 14: Pow2 = 16384
        Case 15: Pow2 = 32768
        Case 16: Pow2 = 65536
        Case 17: Pow2 = 131072
        Case 18: Pow2 = 262144
        Case 19: Pow2 = 524288
        Case 20: Pow2 = 1048576
        Case 21: Pow2 = 2097152
        Case 22: Pow2 = 4194304
        Case 23: Pow2 = 8388608
        Case 24: Pow2 = 16777216
        Case 25: Pow2 = 33554432
        Case 26: Pow2 = 67108864
        Case 27: Pow2 = 134217728
        Case 28: Pow2 = 268435456
        Case 29: Pow2 = 536870912
        Case 30: Pow2 = 1073741824
        Case 31: Pow2 = &H80000000
        Case Else: Pow2 = 0
    End Select
End Function

Public Function U32Shl(ByVal v As Long, ByVal n As Long) As Long
    Dim mask As Long
    Dim d As Double
    If n <= 0 Then
        U32Shl = v
    ElseIf n >= 32 Then
        U32Shl = 0
    Else
        ' Do not compute 'v * 2^n' in Long arithmetic: VB6 raises an
        ' overflow error (or, even with OverflowCheck=0, cannot represent
        ' the intermediate above 2^31-1). Mask to the bits that survive,
        ' then multiply in Double, where every product below 2^32 is exact.
        mask = U32Shr(-1, n)
        d = U32ToDouble(v And mask) * U32ToDouble(Pow2(n))
        U32Shl = DoubleToU32(d)
    End If
End Function

Public Function U32Shr(ByVal v As Long, ByVal n As Long) As Long
    Dim r As Long
    If n <= 0 Then
        U32Shr = v
        Exit Function
    End If
    If n >= 32 Then
        U32Shr = 0
        Exit Function
    End If
    If n = 31 Then
        If (v And &H80000000) <> 0 Then U32Shr = 1 Else U32Shr = 0
        Exit Function
    End If
    r = (v And &H7FFFFFFF) \ Pow2(n)
    If (v And &H80000000) <> 0 Then r = r Or Pow2(31 - n)
    U32Shr = r
End Function

Public Function U32Div(ByVal a As Long, ByVal b As Long) As Long
    If b = 0 Then
        U32Div = 0
    Else
        U32Div = DoubleToU32(Int(U32ToDouble(a) / U32ToDouble(b)))
    End If
End Function

Public Function U32Mod(ByVal a As Long, ByVal b As Long) As Long
    Dim q As Long
    If b = 0 Then
        U32Mod = 0
    Else
        q = U32Div(a, b)
        ' 'a' and 'q*b' are unsigned bit patterns; the subtraction must wrap
        ' (plain Long subtraction underflows when 'a' has its high bit set).
        U32Mod = SubW32(a, MulW32(q, b))
    End If
End Function

' Unsigned comparison: flip the sign bit, then use signed ordering.
Public Function U32Cmp(ByVal a As Long, ByVal b As Long) As Long
    Dim sa As Long
    Dim sb As Long
    If a = b Then
        U32Cmp = 0
        Exit Function
    End If
    sa = a Xor &H80000000
    sb = b Xor &H80000000
    If sa < sb Then U32Cmp = -1 Else U32Cmp = 1
End Function

Public Function U32Less(ByVal a As Long, ByVal b As Long) As Boolean
    U32Less = (U32Cmp(a, b) < 0)
End Function

Public Function U32LessEq(ByVal a As Long, ByVal b As Long) As Boolean
    U32LessEq = (U32Cmp(a, b) <= 0)
End Function

'--- ANSI / byte string helpers -------------------------------------------------
' These convert between VB6 strings and the raw ANSI bytes used by Lua.
' Lua strings themselves are always kept as (pointer, length) blocks.

Public Function CStringLenA(ByVal p As Long) As Long
    If p = 0 Then Exit Function
    CStringLenA = lstrlenA(p)
End Function

Public Function AllocCStringA(ByVal s As String) As Long
    Dim b() As Byte
    Dim n As Long
    Dim p As Long

    If Len(s) = 0 Then
        AllocCStringA = MemAllocZero(1)
        Exit Function
    End If

    b = StrConv(s, vbFromUnicode)
    n = UBound(b) - LBound(b) + 1
    p = MemAlloc(n + 1)
    If p <> 0 Then
        CopyMemory ByVal p, ByVal VarPtr(b(LBound(b))), n
        MemPutByte p + n, 0
    End If
    AllocCStringA = p
End Function

Public Function CStringA(ByVal p As Long) As String
    Dim n As Long
    Dim b() As Byte
    If p = 0 Then Exit Function
    n = lstrlenA(p)
    If n <= 0 Then Exit Function
    ReDim b(0 To n - 1)
    CopyMemory ByVal VarPtr(b(0)), ByVal p, n
    CStringA = StrConv(b, vbUnicode)
End Function

' Byte-safe C-string allocation: each VB6 character contributes its low byte.
' Use this (not AllocCStringA) whenever the string may contain arbitrary Lua
' bytes, e.g. UTF-8 produced by luaO_pushfstring's '%U'.
Public Function AllocCStringBytes(ByVal s As String) As Long
    Dim i As Long
    Dim n As Long
    Dim p As Long
    Dim w As Long

    n = Len(s)
    p = MemAlloc(n + 1)
    If p = 0 Then Exit Function
    For i = 1 To n
        w = AscW(Mid$(s, i, 1))
        If w < 0 Then w = w + 65536
        MemPutByte p + i - 1, w And &HFF&
    Next i
    MemPutByte p + n, 0
    AllocCStringBytes = p
End Function

' Byte-safe conversion of a raw block to a VB6 String (one char per byte).
Public Function BytesToVBString(ByVal p As Long, ByVal n As Long) As String
    Dim s As String
    Dim i As Long

    If p = 0 Or n <= 0 Then Exit Function
    s = String$(n, vbNullChar)
    For i = 0 To n - 1
        Mid$(s, i + 1, 1) = ChrW$(MemGetByte(p + i))
    Next i
    BytesToVBString = s
End Function

' Convert an arbitrary byte block (which may contain NUL) to a VB6 string.
' Lua's own strings remain raw blocks; this is for diagnostics/host strings.
Public Function PtrToVBString(ByVal p As Long, ByVal n As Long) As String
    Dim b() As Byte
    Dim s As String
    Dim i As Long

    If p = 0 Or n <= 0 Then Exit Function

    ReDim b(0 To n - 1)
    CopyMemory ByVal VarPtr(b(0)), ByVal p, n
    s = StrConv(b, vbUnicode)

    ' Fallback for environments where StrConv truncates at NUL.
    If Len(s) <> n Then
        s = String$(n, vbNullChar)
        For i = 0 To n - 1
            Mid$(s, i + 1, 1) = ChrW$(MemGetByte(p + i))
        Next i
    End If
    PtrToVBString = s
End Function

Public Function VBStringToAnsiBytes(ByVal s As String) As Variant
    ' Returns a Variant containing a Byte() array; kept for callers that need
    ' an owning copy. Prefer AllocCStringA for C-string interop.
    If Len(s) = 0 Then
        VBStringToAnsiBytes = Array()
    Else
        VBStringToAnsiBytes = StrConv(s, vbFromUnicode)
    End If
End Function

' C-string duplication (block owned by the port).
Public Function CStringDupA(ByVal p As Long) As Long
    Dim n As Long
    Dim q As Long
    If p = 0 Then Exit Function
    n = lstrlenA(p)
    q = MemAlloc(n + 1)
    If q <> 0 Then MemCopy q, p, n + 1
    CStringDupA = q
End Function

'--- low-level diagnostics ------------------------------------------------------
' Writes a line to a file without using VB6's file-number subsystem. Useful
' from the self-test and from code paths that must not allocate Lua memory.
Public Sub DebugWriteLine(ByVal path As String, ByVal msg As String)
    Dim h As Long
    Dim n As Long
    Dim b() As Byte
    h = CreateFileA(path, &H40000000, &H3, 0&, &H4, &H80, 0&) ' GENERIC_WRITE, OPEN_ALWAYS
    If h = -1 Then Exit Sub
    If Len(msg) > 0 Then
        b = StrConv(msg & vbCrLf, vbFromUnicode)
        n = UBound(b) - LBound(b) + 1
        SetFilePointer h, 0, 0, 2            ' FILE_END
        WriteFile h, b(LBound(b)), n, n, 0&
    End If
    CloseHandle h
End Sub
