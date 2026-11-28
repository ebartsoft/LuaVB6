Attribute VB_Name = "mTValue"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' TValue, TString, Udata, table-node and closure accessors.
'
' These functions are the VB6 spelling of lobject.h's macros. Parameters that
' are C pointers are VB6 Long addresses. "L" parameters are accepted to keep
' call sites identical to the C source even though assertions are disabled.
'===============================================================================
Option Explicit

'--- raw tags -------------------------------------------------------------------
Public Function rawtt(ByVal o As Long) As Long
    rawtt = MemGetByte(o + TV_TT)
End Function

Public Function novariant(ByVal t As Long) As Long
    novariant = t And &HF
End Function

Public Function withvariant(ByVal t As Long) As Long
    withvariant = t And &H3F
End Function

Public Function ttypetag(ByVal o As Long) As Long
    ttypetag = rawtt(o) And &H3F
End Function

Public Function ttype(ByVal o As Long) As Long
    ttype = rawtt(o) And &HF
End Function

Public Function checktag(ByVal o As Long, ByVal t As Long) As Boolean
    checktag = (rawtt(o) = t)
End Function

Public Function checktype(ByVal o As Long, ByVal t As Long) As Boolean
    checktype = (ttype(o) = t)
End Function

Public Sub settt_(ByVal o As Long, ByVal t As Long)
    MemPutByte o + TV_TT, t
End Sub

Public Function iscollectable(ByVal o As Long) As Boolean
    iscollectable = ((rawtt(o) And BIT_ISCOLLECTABLE) <> 0)
End Function

Public Function gcvalue(ByVal o As Long) As Long
    gcvalue = MemGetLong(o + TV_VALUE)
End Function

Public Function gcvalueraw(ByVal pValue As Long) As Long
    gcvalueraw = MemGetLong(pValue)
End Function

Public Function righttt(ByVal o As Long) As Boolean
    righttt = (ttypetag(o) = MemGetByte(gcvalue(o) + GC_TT))
End Function

Public Sub checkliveness(ByVal L As Long, ByVal o As Long)
    ' Assertions are compiled out, as in a release C build.
End Sub

'--- value copy -----------------------------------------------------------------
Public Sub setobj(ByVal L As Long, ByVal o1 As Long, ByVal o2 As Long)
    MemCopy o1 + TV_VALUE, o2 + TV_VALUE, 8
    MemPutByte o1 + TV_TT, MemGetByte(o2 + TV_TT)
End Sub

Public Sub setobjs2s(ByVal L As Long, ByVal o1 As Long, ByVal o2 As Long)
    setobj L, o1, o2
End Sub

Public Sub setobj2s(ByVal L As Long, ByVal o1 As Long, ByVal o2 As Long)
    setobj L, o1, o2
End Sub

Public Sub setobjt2t(ByVal L As Long, ByVal o1 As Long, ByVal o2 As Long)
    setobj L, o1, o2
End Sub

Public Sub setobj2n(ByVal L As Long, ByVal o1 As Long, ByVal o2 As Long)
    setobj L, o1, o2
End Sub

Public Sub setobj2t(ByVal L As Long, ByVal o1 As Long, ByVal o2 As Long)
    setobj L, o1, o2
End Sub

'--- conversion of a StackValue to its embedded TValue --------------------------
Public Function s2v(ByVal o As Long) As Long
    s2v = o
End Function

'--- nil ------------------------------------------------------------------------
Public Function ttisnil(ByVal o As Long) As Boolean
    ttisnil = (ttype(o) = LUA_TNIL)
End Function

Public Function ttisstrictnil(ByVal o As Long) As Boolean
    ttisstrictnil = (rawtt(o) = LUA_VNIL)
End Function

Public Function isabstkey(ByVal o As Long) As Boolean
    isabstkey = (rawtt(o) = LUA_VABSTKEY)
End Function

Public Function isnonstrictnil(ByVal o As Long) As Boolean
    isnonstrictnil = (ttisnil(o) And Not ttisstrictnil(o))
End Function

Public Function isempty(ByVal o As Long) As Boolean
    isempty = ttisnil(o)
End Function

' C code frequently writes 'slot != NULL && !isempty(slot)'. VB6 'And' is
' bitwise and always evaluates both sides, so calling isempty(0) would read
' address 0. This helper supplies the short-circuit semantics.
Public Function slotHasValue(ByVal slot As Long) As Boolean
    If slot = 0 Then Exit Function
    slotHasValue = Not isempty(slot)
End Function

Public Sub setnilvalue(ByVal o As Long)
    MemPutByte o + TV_TT, LUA_VNIL
End Sub

Public Sub setempty(ByVal o As Long)
    MemPutByte o + TV_TT, LUA_VEMPTY
End Sub

'--- booleans -------------------------------------------------------------------
Public Function ttisboolean(ByVal o As Long) As Boolean
    ttisboolean = (ttype(o) = LUA_TBOOLEAN)
End Function

Public Function ttisfalse(ByVal o As Long) As Boolean
    ttisfalse = (rawtt(o) = LUA_VFALSE)
End Function

Public Function ttistrue(ByVal o As Long) As Boolean
    ttistrue = (rawtt(o) = LUA_VTRUE)
End Function

Public Function l_isfalse(ByVal o As Long) As Boolean
    l_isfalse = (ttisfalse(o) Or ttisnil(o))
End Function

Public Sub setbfvalue(ByVal o As Long)
    MemPutByte o + TV_TT, LUA_VFALSE
End Sub

Public Sub setbtvalue(ByVal o As Long)
    MemPutByte o + TV_TT, LUA_VTRUE
End Sub

'--- threads --------------------------------------------------------------------
Public Function ttisthread(ByVal o As Long) As Boolean
    ttisthread = (rawtt(o) = ctb(LUA_VTHREAD))
End Function

Public Function thvalue(ByVal o As Long) As Long
    thvalue = MemGetLong(o + TV_VALUE)
End Function

Public Sub setthvalue(ByVal L As Long, ByVal o As Long, ByVal x As Long)
    MemPutLong o + TV_VALUE, x
    MemPutByte o + TV_TT, ctb(LUA_VTHREAD)
End Sub

'--- numbers --------------------------------------------------------------------
Public Function ttisnumber(ByVal o As Long) As Boolean
    ttisnumber = (ttype(o) = LUA_TNUMBER)
End Function

Public Function ttisfloat(ByVal o As Long) As Boolean
    ttisfloat = (rawtt(o) = LUA_VNUMFLT)
End Function

Public Function ttisinteger(ByVal o As Long) As Boolean
    ttisinteger = (rawtt(o) = LUA_VNUMINT)
End Function

Public Function ivalue64(ByVal o As Long) As Currency
    ivalue64 = I64From(MemGetLong(o + TV_VALUE), MemGetLong(o + TV_VALUE + 4))
End Function

Public Function ivalue(ByVal o As Long) As Long
    ' Compatibility view used by 32-bit-range code paths. The 64-bit core uses
    ' ivalue64; this returns the low 32 bits like a C narrowing cast.
    ivalue = MemGetLong(o + TV_VALUE)
End Function

Public Function fltvalue(ByVal o As Long) As Double
    fltvalue = MemGetDouble(o + TV_VALUE)
End Function

Public Function nvalue(ByVal o As Long) As Double
    If ttisinteger(o) Then
        nvalue = I64ToDouble(ivalue64(o))
    Else
        nvalue = fltvalue(o)
    End If
End Function

Public Function fltvalueraw(ByVal pValue As Long) As Double
    fltvalueraw = MemGetDouble(pValue)
End Function

Public Function ivalueraw64(ByVal pValue As Long) As Currency
    ivalueraw64 = I64From(MemGetLong(pValue), MemGetLong(pValue + 4))
End Function

Public Function ivalueraw(ByVal pValue As Long) As Long
    ivalueraw = MemGetLong(pValue)
End Function

Public Sub setfltvalue(ByVal o As Long, ByVal x As Double)
    MemPutDouble o + TV_VALUE, x
    MemPutByte o + TV_TT, LUA_VNUMFLT
End Sub

Public Sub chgfltvalue(ByVal o As Long, ByVal x As Double)
    MemPutDouble o + TV_VALUE, x
End Sub

Public Sub setivalue64(ByVal o As Long, ByVal x As Currency)
    MemPutLong o + TV_VALUE, I64Lo(x)
    MemPutLong o + TV_VALUE + 4, I64Hi(x)
    MemPutByte o + TV_TT, LUA_VNUMINT
End Sub

Public Sub chgivalue64(ByVal o As Long, ByVal x As Currency)
    MemPutLong o + TV_VALUE, I64Lo(x)
    MemPutLong o + TV_VALUE + 4, I64Hi(x)
End Sub

Public Sub setivalue(ByVal o As Long, ByVal x As Long)
    setivalue64 o, I64FromLong(x)
End Sub

Public Sub chgivalue(ByVal o As Long, ByVal x As Long)
    chgivalue64 o, I64FromLong(x)
End Sub

'--- strings --------------------------------------------------------------------
Public Function ttisstring(ByVal o As Long) As Boolean
    ttisstring = (ttype(o) = LUA_TSTRING)
End Function

Public Function ttisshrstring(ByVal o As Long) As Boolean
    ttisshrstring = (rawtt(o) = ctb(LUA_VSHRSTR))
End Function

Public Function ttislngstring(ByVal o As Long) As Boolean
    ttislngstring = (rawtt(o) = ctb(LUA_VLNGSTR))
End Function

Public Function tsvalue(ByVal o As Long) As Long
    tsvalue = MemGetLong(o + TV_VALUE)
End Function

Public Function tsvalueraw(ByVal pValue As Long) As Long
    tsvalueraw = MemGetLong(pValue)
End Function

Public Sub setsvalue(ByVal L As Long, ByVal o As Long, ByVal x As Long)
    MemPutLong o + TV_VALUE, x
    MemPutByte o + TV_TT, ctb(MemGetByte(x + TS_TT))
End Sub

Public Sub setsvalue2s(ByVal L As Long, ByVal o As Long, ByVal s As Long)
    setsvalue L, o, s
End Sub

Public Sub setsvalue2n(ByVal L As Long, ByVal o As Long, ByVal s As Long)
    setsvalue L, o, s
End Sub

Public Function getstr(ByVal ts As Long) As Long
    getstr = ts + TS_CONTENTS
End Function

Public Function getlngstr(ByVal ts As Long) As Long
    getlngstr = ts + TS_CONTENTS
End Function

Public Function getshrstr(ByVal ts As Long) As Long
    getshrstr = ts + TS_CONTENTS
End Function

Public Function tsslen(ByVal ts As Long) As Long
    Dim shrlen As Long
    shrlen = MemGetByte(ts + TS_SHRLEN)
    If shrlen <> SHRLEN_LONG Then
        tsslen = shrlen
    Else
        tsslen = MemGetLong(ts + TS_U)
    End If
End Function

'--- light/full userdata --------------------------------------------------------
Public Function ttislightuserdata(ByVal o As Long) As Boolean
    ttislightuserdata = (rawtt(o) = LUA_VLIGHTUSERDATA)
End Function

Public Function ttisfulluserdata(ByVal o As Long) As Boolean
    ttisfulluserdata = (rawtt(o) = ctb(LUA_VUSERDATA))
End Function

Public Function pvalue(ByVal o As Long) As Long
    pvalue = MemGetLong(o + TV_VALUE)
End Function

Public Function uvalue(ByVal o As Long) As Long
    uvalue = MemGetLong(o + TV_VALUE)
End Function

Public Function pvalueraw(ByVal pValue As Long) As Long
    pvalueraw = MemGetLong(pValue)
End Function

Public Sub setpvalue(ByVal o As Long, ByVal x As Long)
    MemPutLong o + TV_VALUE, x
    MemPutByte o + TV_TT, LUA_VLIGHTUSERDATA
End Sub

Public Sub setuvalue(ByVal L As Long, ByVal o As Long, ByVal x As Long)
    MemPutLong o + TV_VALUE, x
    MemPutByte o + TV_TT, ctb(LUA_VUSERDATA)
End Sub

Public Function udatamemoffset(ByVal nuv As Long) As Long
    If nuv = 0 Then
        udatamemoffset = UD0_BINDATA
    Else
        udatamemoffset = UD_UV + (UD_UV_SIZE * nuv)
    End If
End Function

Public Function getudatamem(ByVal u As Long) As Long
    getudatamem = u + udatamemoffset(MemGetUShort(u + UD_NUVALUE))
End Function

Public Function sizeudata(ByVal nuv As Long, ByVal nb As Long) As Long
    sizeudata = udatamemoffset(nuv) + nb
End Function

'--- functions / closures -------------------------------------------------------
Public Function ttisfunction(ByVal o As Long) As Boolean
    ttisfunction = (ttype(o) = LUA_TFUNCTION)
End Function

Public Function ttisLclosure(ByVal o As Long) As Boolean
    ttisLclosure = (rawtt(o) = ctb(LUA_VLCL))
End Function

Public Function ttislcf(ByVal o As Long) As Boolean
    ttislcf = (rawtt(o) = LUA_VLCF)
End Function

Public Function ttislvbf(ByVal o As Long) As Boolean
    ttislvbf = (rawtt(o) = LUA_VLVBF)
End Function

Public Function ttisCclosure(ByVal o As Long) As Boolean
    ttisCclosure = (rawtt(o) = ctb(LUA_VCCL))
End Function

Public Function ttisVBclosure(ByVal o As Long) As Boolean
    ttisVBclosure = (rawtt(o) = ctb(LUA_VVBCL))
End Function

Public Function ttisclosure(ByVal o As Long) As Boolean
    ttisclosure = (ttisLclosure(o) Or ttisCclosure(o))
End Function

Public Function isLfunction(ByVal o As Long) As Boolean
    isLfunction = ttisLclosure(o)
End Function

Public Function clvalue(ByVal o As Long) As Long
    clvalue = MemGetLong(o + TV_VALUE)
End Function

Public Function clLvalue(ByVal o As Long) As Long
    clLvalue = MemGetLong(o + TV_VALUE)
End Function

Public Function clCvalue(ByVal o As Long) As Long
    clCvalue = MemGetLong(o + TV_VALUE)
End Function

Public Function fvalue(ByVal o As Long) As Long
    fvalue = MemGetLong(o + TV_VALUE)
End Function

Public Function fvalueraw(ByVal pValue As Long) As Long
    fvalueraw = MemGetLong(pValue)
End Function

Public Function clVBvalue(ByVal o As Long) As Long
    clVBvalue = MemGetLong(o + TV_VALUE)
End Function

Public Sub setclLvalue(ByVal L As Long, ByVal o As Long, ByVal x As Long)
    MemPutLong o + TV_VALUE, x
    MemPutByte o + TV_TT, ctb(LUA_VLCL)
End Sub

Public Sub setclLvalue2s(ByVal L As Long, ByVal o As Long, ByVal cl As Long)
    setclLvalue L, o, cl
End Sub

Public Sub setfvalue(ByVal o As Long, ByVal x As Long)
    MemPutLong o + TV_VALUE, x
    MemPutByte o + TV_TT, LUA_VLCF
End Sub

Public Sub setVBfvalue(ByVal o As Long, ByVal x As Long)
    MemPutLong o + TV_VALUE, x
    MemPutByte o + TV_TT, LUA_VLVBF
End Sub

Public Sub setclCvalue(ByVal L As Long, ByVal o As Long, ByVal x As Long)
    MemPutLong o + TV_VALUE, x
    MemPutByte o + TV_TT, ctb(LUA_VCCL)
End Sub

Public Sub setclVBvalue(ByVal L As Long, ByVal o As Long, ByVal x As Long)
    MemPutLong o + TV_VALUE, x
    MemPutByte o + TV_TT, ctb(LUA_VVBCL)
End Sub

Public Function getproto(ByVal o As Long) As Long
    getproto = MemGetLong(clLvalue(o) + LC_P)
End Function

'--- tables ---------------------------------------------------------------------
Public Function ttistable(ByVal o As Long) As Boolean
    ttistable = (rawtt(o) = ctb(LUA_VTABLE))
End Function

Public Function hvalue(ByVal o As Long) As Long
    hvalue = MemGetLong(o + TV_VALUE)
End Function

Public Sub sethvalue(ByVal L As Long, ByVal o As Long, ByVal x As Long)
    MemPutLong o + TV_VALUE, x
    MemPutByte o + TV_TT, ctb(LUA_VTABLE)
End Sub

Public Sub sethvalue2s(ByVal L As Long, ByVal o As Long, ByVal h As Long)
    sethvalue L, o, h
End Sub

Public Function gval(ByVal n As Long) As Long
    gval = n + ND_VALUE
End Function

Public Function gnext(ByVal n As Long) As Long
    gnext = MemGetLong(n + ND_NEXT)
End Function

Public Function gnode(ByVal t As Long, ByVal i As Long) As Long
    gnode = MemGetLong(t + TB_NODE) + (i * ND_SIZE)
End Function

Public Function sizenode(ByVal t As Long) As Long
    sizenode = Pow2(MemGetByte(t + TB_LSIZENODE))
End Function

Public Function isdummy(ByVal t As Long) As Boolean
    isdummy = (MemGetLong(t + TB_LASTFREE) = 0)
End Function

Public Function allocsizenode(ByVal t As Long) As Long
    If isdummy(t) Then
        allocsizenode = 0
    Else
        allocsizenode = sizenode(t)
    End If
End Function

Public Function twoto(ByVal x As Long) As Long
    twoto = Pow2(x)
End Function

Public Function lmod(ByVal s As Long, ByVal size As Long) As Long
    lmod = s And (size - 1)
End Function

'--- table nodes ----------------------------------------------------------------
Public Function keytt(ByVal n As Long) As Long
    keytt = MemGetByte(n + ND_KEYTT)
End Function

Public Function keyval(ByVal n As Long) As Long
    keyval = n + ND_KEYVAL
End Function

Public Function keyival(ByVal n As Long) As Long
    keyival = MemGetLong(n + ND_KEYVAL)
End Function

Public Function keyival64(ByVal n As Long) As Currency
    keyival64 = I64From(MemGetLong(n + ND_KEYVAL), MemGetLong(n + ND_KEYVAL + 4))
End Function

Public Function keyisnil(ByVal n As Long) As Boolean
    keyisnil = (keytt(n) = LUA_TNIL)
End Function

Public Function keyisinteger(ByVal n As Long) As Boolean
    keyisinteger = (keytt(n) = LUA_VNUMINT)
End Function

Public Function keyisshrstr(ByVal n As Long) As Boolean
    keyisshrstr = (keytt(n) = ctb(LUA_VSHRSTR))
End Function

Public Function keystrval(ByVal n As Long) As Long
    keystrval = MemGetLong(n + ND_KEYVAL)
End Function

Public Sub setnilkey(ByVal n As Long)
    MemPutByte n + ND_KEYTT, LUA_TNIL
End Sub

Public Function keyiscollectable(ByVal n As Long) As Boolean
    keyiscollectable = ((keytt(n) And BIT_ISCOLLECTABLE) <> 0)
End Function

Public Function gckey(ByVal n As Long) As Long
    gckey = MemGetLong(n + ND_KEYVAL)
End Function

Public Function gckeyN(ByVal n As Long) As Long
    If keyiscollectable(n) Then
        gckeyN = gckey(n)
    Else
        gckeyN = 0
    End If
End Function

Public Sub setdeadkey(ByVal n As Long)
    MemPutByte n + ND_KEYTT, LUA_TDEADKEY
End Sub

Public Function keyisdead(ByVal n As Long) As Boolean
    keyisdead = (keytt(n) = LUA_TDEADKEY)
End Function

Public Sub setnodekey(ByVal L As Long, ByVal n As Long, ByVal o As Long)
    MemCopy n + ND_KEYVAL, o + TV_VALUE, 8
    MemPutByte n + ND_KEYTT, MemGetByte(o + TV_TT)
End Sub

Public Sub getnodekey(ByVal L As Long, ByVal o As Long, ByVal n As Long)
    MemCopy o + TV_VALUE, n + ND_KEYVAL, 8
    MemPutByte o + TV_TT, MemGetByte(n + ND_KEYTT)
End Sub

Public Function nodefromval(ByVal v As Long) As Long
    nodefromval = v
End Function
