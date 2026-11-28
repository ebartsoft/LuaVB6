Attribute VB_Name = "mCallbacks"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Function-pointer invocation.
'
' VB6 has AddressOf but no native function pointers. Every C callback in the
' port is a stdcall VB6 procedure; pointers are Long values obtained with
' AddressOf. DispCallFunc (oleaut32) performs the call.
'
' Layout of VARIANTARG on Win32 (16 bytes):
'   0: VARTYPE vt (2 bytes) + 3 reserved shorts
'   8: 8-byte value area (Long in the low 4 bytes, Double for VT_R8)
'
' DispCallFunc on current Windows has eight parameters, the last of which
' receives the return value. Passing only the historical seven parameters is
' a stack-corrupting bug; do not "simplify" this declaration.
'
' Limitations discovered by experiment (VB6 6.0 / Windows):
'   * VT_R8 arguments work.
'   * VT_R8 *returns* crash the process, so floating-point C functions
'     (strtod, floor, pow, ...) are implemented in VB6 in mCRT instead.
'   * AddressOf cannot be applied to a VB6 function returning Double.
'     All Lua callbacks return Long, so this does not matter.
'===============================================================================
Option Explicit

Public Type LuaVariantArg
    vt As Integer
    r1 As Integer
    r2 As Integer
    r3 As Integer
    lo As Long
    hi As Long
End Type

Private Declare Function DispCallFunc Lib "oleaut32.dll" ( _
    ByVal pvInstance As Long, ByVal oVft As Long, ByVal cc As Long, _
    ByVal vtReturn As Integer, ByVal cActuals As Long, _
    ByRef prgvt As Integer, ByRef prgpvarg As Long, _
    ByRef pvargResult As LuaVariantArg) As Long

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As Long, ByVal Source As Long, ByVal Length As Long)

' CALLCONV
Public Const CC_CDECL As Long = 1
Public Const CC_STDCALL As Long = 4

' VARTYPE values used by this port
Public Const VT_EMPTY As Integer = 0
Public Const VT_I4 As Integer = 3
Public Const VT_R8 As Integer = 5
Public Const VT_I8 As Integer = 20
Public Const VT_UI8 As Integer = 21
Public Const VT_BOOL As Integer = 11

'--- AddressOf conversion -------------------------------------------------------
' VB6 rejects a direct assignment of the AddressOf operator:
'
'     pfn = AddressOf someProc        ' Syntax error
'
' The operator is only legal as an argument in a procedure call. Passing it to
' a VB6 function that takes ByVal Long works and yields the code address:
'
'     pfn = FnPtr(AddressOf someProc) ' OK
'
' Every capture of a procedure address in this port goes through FnPtr.
Public Function FnPtr(ByVal p As Long) As Long
    FnPtr = p
End Function

'--- generic invokers -----------------------------------------------------------
' Each argument is passed as VT_I4 (pointer-sized values, integers, and
' pointer-to-struct arguments all fit in 32 bits).
Public Function DispCall0(ByVal pfn As Long, ByVal cc As Long, ByVal vtRet As Integer, ByRef res As LuaVariantArg) As Long
    Dim vt(0 To 0) As Integer
    Dim va(0 To 0) As LuaVariantArg
    Dim ptrs(0 To 0) As Long
    vt(0) = VT_I4
    va(0).vt = VT_I4
    va(0).lo = 0
    ptrs(0) = VarPtr(va(0))
    res.vt = VT_EMPTY
    DispCall0 = DispCallFunc(0, pfn, cc, vtRet, 0, vt(0), ptrs(0), res)
End Function

Public Function DispCall1(ByVal pfn As Long, ByVal cc As Long, ByVal vtRet As Integer, ByVal a1 As Long, ByRef res As LuaVariantArg) As Long
    Dim vt(0 To 0) As Integer
    Dim va(0 To 0) As LuaVariantArg
    Dim ptrs(0 To 0) As Long
    vt(0) = VT_I4: va(0).vt = VT_I4: va(0).lo = a1
    ptrs(0) = VarPtr(va(0))
    res.vt = VT_EMPTY
    DispCall1 = DispCallFunc(0, pfn, cc, vtRet, 1, vt(0), ptrs(0), res)
End Function

Public Function DispCall2(ByVal pfn As Long, ByVal cc As Long, ByVal vtRet As Integer, ByVal a1 As Long, ByVal a2 As Long, ByRef res As LuaVariantArg) As Long
    Dim vt(0 To 1) As Integer
    Dim va(0 To 1) As LuaVariantArg
    Dim ptrs(0 To 1) As Long
    vt(0) = VT_I4: va(0).vt = VT_I4: va(0).lo = a1
    vt(1) = VT_I4: va(1).vt = VT_I4: va(1).lo = a2
    ptrs(0) = VarPtr(va(0))
    ptrs(1) = VarPtr(va(1))
    res.vt = VT_EMPTY
    DispCall2 = DispCallFunc(0, pfn, cc, vtRet, 2, vt(0), ptrs(0), res)
End Function

Public Function DispCall3(ByVal pfn As Long, ByVal cc As Long, ByVal vtRet As Integer, ByVal a1 As Long, ByVal a2 As Long, ByVal a3 As Long, ByRef res As LuaVariantArg) As Long
    Dim vt(0 To 2) As Integer
    Dim va(0 To 2) As LuaVariantArg
    Dim ptrs(0 To 2) As Long
    vt(0) = VT_I4: va(0).vt = VT_I4: va(0).lo = a1
    vt(1) = VT_I4: va(1).vt = VT_I4: va(1).lo = a2
    vt(2) = VT_I4: va(2).vt = VT_I4: va(2).lo = a3
    ptrs(0) = VarPtr(va(0))
    ptrs(1) = VarPtr(va(1))
    ptrs(2) = VarPtr(va(2))
    res.vt = VT_EMPTY
    DispCall3 = DispCallFunc(0, pfn, cc, vtRet, 3, vt(0), ptrs(0), res)
End Function

Public Function DispCall4(ByVal pfn As Long, ByVal cc As Long, ByVal vtRet As Integer, ByVal a1 As Long, ByVal a2 As Long, ByVal a3 As Long, ByVal a4 As Long, ByRef res As LuaVariantArg) As Long
    Dim vt(0 To 3) As Integer
    Dim va(0 To 3) As LuaVariantArg
    Dim ptrs(0 To 3) As Long
    vt(0) = VT_I4: va(0).vt = VT_I4: va(0).lo = a1
    vt(1) = VT_I4: va(1).vt = VT_I4: va(1).lo = a2
    vt(2) = VT_I4: va(2).vt = VT_I4: va(2).lo = a3
    vt(3) = VT_I4: va(3).vt = VT_I4: va(3).lo = a4
    ptrs(0) = VarPtr(va(0))
    ptrs(1) = VarPtr(va(1))
    ptrs(2) = VarPtr(va(2))
    ptrs(3) = VarPtr(va(3))
    res.vt = VT_EMPTY
    DispCall4 = DispCallFunc(0, pfn, cc, vtRet, 4, vt(0), ptrs(0), res)
End Function

Public Function DispCall5(ByVal pfn As Long, ByVal cc As Long, ByVal vtRet As Integer, ByVal a1 As Long, ByVal a2 As Long, ByVal a3 As Long, ByVal a4 As Long, ByVal a5 As Long, ByRef res As LuaVariantArg) As Long
    Dim vt(0 To 4) As Integer
    Dim va(0 To 4) As LuaVariantArg
    Dim ptrs(0 To 4) As Long
    vt(0) = VT_I4: va(0).vt = VT_I4: va(0).lo = a1
    vt(1) = VT_I4: va(1).vt = VT_I4: va(1).lo = a2
    vt(2) = VT_I4: va(2).vt = VT_I4: va(2).lo = a3
    vt(3) = VT_I4: va(3).vt = VT_I4: va(3).lo = a4
    vt(4) = VT_I4: va(4).vt = VT_I4: va(4).lo = a5
    ptrs(0) = VarPtr(va(0))
    ptrs(1) = VarPtr(va(1))
    ptrs(2) = VarPtr(va(2))
    ptrs(3) = VarPtr(va(3))
    ptrs(4) = VarPtr(va(4))
    res.vt = VT_EMPTY
    DispCall5 = DispCallFunc(0, pfn, cc, vtRet, 5, vt(0), ptrs(0), res)
End Function

' General form used by mCRT for printf-like calls with mixed VT_I4/VT_R8
' arguments. The caller fills values(0..nArgs-1) (including vt) and vtypes is
' overwritten with the matching VARTYPE array.
Public Function DispCallV(ByVal pfn As Long, ByVal cc As Long, ByVal vtRet As Integer, _
                          ByVal nArgs As Long, ByRef vtypes() As Integer, _
                          ByRef values() As LuaVariantArg, ByRef res As LuaVariantArg) As Long
    Dim ptrs() As Long
    Dim i As Long

    If nArgs < 1 Then
        Dim dvt(0 To 0) As Integer
        Dim dva(0 To 0) As LuaVariantArg
        Dim dptr(0 To 0) As Long
        dvt(0) = VT_I4
        dva(0).vt = VT_I4
        dva(0).lo = 0
        dptr(0) = VarPtr(dva(0))
        res.vt = VT_EMPTY
        DispCallV = DispCallFunc(0, pfn, cc, vtRet, 0, dvt(0), dptr(0), res)
        Exit Function
    End If

    ReDim ptrs(0 To nArgs - 1)
    For i = 0 To nArgs - 1
        vtypes(i) = values(i).vt
        ptrs(i) = VarPtr(values(i))
    Next i
    res.vt = VT_EMPTY
    DispCallV = DispCallFunc(0, pfn, cc, vtRet, nArgs, vtypes(0), ptrs(0), res)
End Function

'--- result readers -------------------------------------------------------------
Public Function ResultI4(ByRef res As LuaVariantArg) As Long
    ResultI4 = res.lo
End Function

Public Function ResultPtr(ByRef res As LuaVariantArg) As Long
    ResultPtr = res.lo
End Function

' VT_R8 returns are not used (DispCallFunc cannot return them safely in this
' environment); kept only for completeness.
Public Function ResultR8(ByRef res As LuaVariantArg) As Double
    Dim d As Double
    CopyMemory ByVal VarPtr(d), ByVal VarPtr(res) + 8, 8
    ResultR8 = d
End Function

Public Function ResultDouble(ByRef res As LuaVariantArg) As Double
    ResultDouble = ResultR8(res)
End Function

'--- Lua callback signatures ----------------------------------------------------
' int (*lua_CFunction)(lua_State *L)
Public Function CallCFunction(ByVal pfn As Long, ByVal L As Long) As Long
    Dim res As LuaVariantArg
    DispCall1 pfn, CC_STDCALL, VT_I4, L, res
    CallCFunction = res.lo
End Function

' void (*Pfunc)(lua_State *L, void *ud)   (ldo.c)
' Used by luaD_rawrunprotected. The port's callbacks are always VB6 (stdcall)
' procedures, so the convention is CC_STDCALL - see docs/ANALYSIS.md D9.
Public Sub CallPfunc(ByVal pfn As Long, ByVal L As Long, ByVal ud As Long)
    Dim res As LuaVariantArg
    DispCall2 pfn, CC_STDCALL, VT_EMPTY, L, ud, res
End Sub

' int (*lua_KFunction)(lua_State *L, int status, lua_KContext ctx)
Public Function CallKFunction(ByVal pfn As Long, ByVal L As Long, ByVal status As Long, ByVal ctx As Long) As Long
    Dim res As LuaVariantArg
    DispCall3 pfn, CC_STDCALL, VT_I4, L, status, ctx, res
    CallKFunction = res.lo
End Function

' const char *(*lua_Reader)(lua_State *L, void *ud, size_t *sz)
Public Function CallReader(ByVal pfn As Long, ByVal L As Long, ByVal ud As Long, ByVal szPtr As Long) As Long
    Dim res As LuaVariantArg
    DispCall3 pfn, CC_STDCALL, VT_I4, L, ud, szPtr, res
    CallReader = res.lo
End Function

' int (*lua_Writer)(lua_State *L, const void *p, size_t sz, void *ud)
Public Function CallWriter(ByVal pfn As Long, ByVal L As Long, ByVal p As Long, ByVal sz As Long, ByVal ud As Long) As Long
    Dim res As LuaVariantArg
    DispCall4 pfn, CC_STDCALL, VT_I4, L, p, sz, ud, res
    CallWriter = res.lo
End Function

' void *(*lua_Alloc)(void *ud, void *ptr, size_t osize, size_t nsize)
Public Function CallAlloc(ByVal pfn As Long, ByVal ud As Long, ByVal ptr As Long, ByVal osize As Long, ByVal nsize As Long) As Long
    Dim res As LuaVariantArg
    DispCall4 pfn, CC_STDCALL, VT_I4, ud, ptr, osize, nsize, res
    CallAlloc = res.lo
End Function

' void (*lua_Hook)(lua_State *L, lua_Debug *ar)
Public Sub CallHook(ByVal pfn As Long, ByVal L As Long, ByVal ar As Long)
    Dim res As LuaVariantArg
    DispCall2 pfn, CC_STDCALL, VT_EMPTY, L, ar, res
End Sub

' void (*lua_WarnFunction)(void *ud, const char *msg, int tocont)
Public Sub CallWarn(ByVal pfn As Long, ByVal ud As Long, ByVal msg As Long, ByVal tocont As Long)
    Dim res As LuaVariantArg
    DispCall3 pfn, CC_STDCALL, VT_EMPTY, ud, msg, tocont, res
End Sub

'--- cdecl helpers (msvcrt and other C libraries) ------------------------------
Public Function CDecl0Int(ByVal pfn As Long) As Long
    Dim res As LuaVariantArg
    DispCall0 pfn, CC_CDECL, VT_I4, res
    CDecl0Int = res.lo
End Function

Public Function CDecl1Int(ByVal pfn As Long, ByVal a1 As Long) As Long
    Dim res As LuaVariantArg
    DispCall1 pfn, CC_CDECL, VT_I4, a1, res
    CDecl1Int = res.lo
End Function

Public Function CDecl2Int(ByVal pfn As Long, ByVal a1 As Long, ByVal a2 As Long) As Long
    Dim res As LuaVariantArg
    DispCall2 pfn, CC_CDECL, VT_I4, a1, a2, res
    CDecl2Int = res.lo
End Function

Public Function CDecl3Int(ByVal pfn As Long, ByVal a1 As Long, ByVal a2 As Long, ByVal a3 As Long) As Long
    Dim res As LuaVariantArg
    DispCall3 pfn, CC_CDECL, VT_I4, a1, a2, a3, res
    CDecl3Int = res.lo
End Function

Public Function CDecl4Int(ByVal pfn As Long, ByVal a1 As Long, ByVal a2 As Long, ByVal a3 As Long, ByVal a4 As Long) As Long
    Dim res As LuaVariantArg
    DispCall4 pfn, CC_CDECL, VT_I4, a1, a2, a3, a4, res
    CDecl4Int = res.lo
End Function

Public Function CDecl5Int(ByVal pfn As Long, ByVal a1 As Long, ByVal a2 As Long, ByVal a3 As Long, ByVal a4 As Long, ByVal a5 As Long) As Long
    Dim res As LuaVariantArg
    DispCall5 pfn, CC_CDECL, VT_I4, a1, a2, a3, a4, a5, res
    CDecl5Int = res.lo
End Function

Public Function StdCall0Int(ByVal pfn As Long) As Long
    Dim res As LuaVariantArg
    DispCall0 pfn, CC_STDCALL, VT_I4, res
    StdCall0Int = res.lo
End Function

Public Function StdCall1Int(ByVal pfn As Long, ByVal a1 As Long) As Long
    Dim res As LuaVariantArg
    DispCall1 pfn, CC_STDCALL, VT_I4, a1, res
    StdCall1Int = res.lo
End Function

Public Function StdCall2Int(ByVal pfn As Long, ByVal a1 As Long, ByVal a2 As Long) As Long
    Dim res As LuaVariantArg
    DispCall2 pfn, CC_STDCALL, VT_I4, a1, a2, res
    StdCall2Int = res.lo
End Function
