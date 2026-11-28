Attribute VB_Name = "mOpCodes"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\lopcodes.c (96 lines), lopnames.h
' Header : lopcodes.h
' Role   : Opcode metadata (names, modes, format accessors)
' Status : TRANSLATED (lopcodes.c 1:1; lopcodes.h/opnames.h macros included)
'
' lopcodes.c contains a single table, luaP_opmodes[NUM_OPCODES]. VB6 has no
' static array initialisers, so the table is stored as hex text and expanded
' by OpCodesInit (the same approach used for luai_ctype_ in mCtype). All opcode
' formats/limits are lopcodes.h macros and are reproduced below.
'
' Instructions are unsigned 32-bit integers. VB6 Long holds exactly the same
' 32-bit pattern, and the release projects are built with overflow checks
' removed (OverflowCheck=-1), so the C shifts and masks map onto VB6's
' bitwise operators. The hot accessors below use constant-folded shifts;
' getarg/setarg remain as the generic reference forms.
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'===============================================================================
Option Explicit

'--- instruction format sizes and positions (lopcodes.h:38-58) ----------------
Public Const SIZE_C As Long = 8
Public Const SIZE_B As Long = 8
Public Const SIZE_Bx As Long = SIZE_C + SIZE_B + 1
Public Const SIZE_A As Long = 8
Public Const SIZE_Ax As Long = SIZE_Bx + SIZE_A
Public Const SIZE_sJ As Long = SIZE_Bx + SIZE_A

Public Const SIZE_OP As Long = 7

Public Const POS_OP As Long = 0

Public Const POS_A As Long = POS_OP + SIZE_OP
Public Const POS_k As Long = POS_A + SIZE_A
Public Const POS_B As Long = POS_k + 1
Public Const POS_C As Long = POS_B + SIZE_B

Public Const POS_Bx As Long = POS_k

Public Const POS_Ax As Long = POS_A

Public Const POS_sJ As Long = POS_A

'--- limits for opcode arguments (lopcodes.h:71-101) --------------------------
' L_INTHASBITS(SIZE_Bx) is true for a 32-bit int, so MAXARG_Bx is (1<<17)-1.
Public Const MAXARG_Bx As Long = 131071
Public Const OFFSET_sBx As Long = 65535          ' MAXARG_Bx >> 1

Public Const MAXARG_Ax As Long = 33554431        ' (1<<25)-1

Public Const MAXARG_sJ As Long = 33554431        ' (1<<25)-1
Public Const OFFSET_sJ As Long = 16777215        ' MAXARG_sJ >> 1

Public Const MAXARG_A As Long = 255
Public Const MAXARG_B As Long = 255
Public Const MAXARG_C As Long = 255
Public Const OFFSET_sC As Long = 127             ' MAXARG_C >> 1

Public Const MAXINDEXRK As Long = MAXARG_B
Public Const NO_REG As Long = MAXARG_A

' number of list items to accumulate before a SETLIST instruction
Public Const LFIELDS_PER_FLUSH As Long = 50

'--- OpCode enumeration (lopcodes.h:197-310, ORDER OP) ------------------------
Public Const OP_MOVE As Long = 0
Public Const OP_LOADI As Long = 1
Public Const OP_LOADF As Long = 2
Public Const OP_LOADK As Long = 3
Public Const OP_LOADKX As Long = 4
Public Const OP_LOADFALSE As Long = 5
Public Const OP_LFALSESKIP As Long = 6
Public Const OP_LOADTRUE As Long = 7
Public Const OP_LOADNIL As Long = 8
Public Const OP_GETUPVAL As Long = 9
Public Const OP_SETUPVAL As Long = 10

Public Const OP_GETTABUP As Long = 11
Public Const OP_GETTABLE As Long = 12
Public Const OP_GETI As Long = 13
Public Const OP_GETFIELD As Long = 14
Public Const OP_SETTABUP As Long = 15
Public Const OP_SETTABLE As Long = 16
Public Const OP_SETI As Long = 17
Public Const OP_SETFIELD As Long = 18
Public Const OP_NEWTABLE As Long = 19
Public Const OP_SELF As Long = 20
Public Const OP_ADDI As Long = 21
Public Const OP_ADDK As Long = 22
Public Const OP_SUBK As Long = 23
Public Const OP_MULK As Long = 24
Public Const OP_MODK As Long = 25
Public Const OP_POWK As Long = 26
Public Const OP_DIVK As Long = 27
Public Const OP_IDIVK As Long = 28
Public Const OP_BANDK As Long = 29
Public Const OP_BORK As Long = 30
Public Const OP_BXORK As Long = 31
Public Const OP_SHRI As Long = 32
Public Const OP_SHLI As Long = 33
Public Const OP_ADD As Long = 34
Public Const OP_SUB As Long = 35
Public Const OP_MUL As Long = 36
Public Const OP_MOD As Long = 37
Public Const OP_POW As Long = 38
Public Const OP_DIV As Long = 39
Public Const OP_IDIV As Long = 40
Public Const OP_BAND As Long = 41
Public Const OP_BOR As Long = 42
Public Const OP_BXOR As Long = 43
Public Const OP_SHL As Long = 44
Public Const OP_SHR As Long = 45
Public Const OP_MMBIN As Long = 46
Public Const OP_MMBINI As Long = 47
Public Const OP_MMBINK As Long = 48
Public Const OP_UNM As Long = 49
Public Const OP_BNOT As Long = 50
Public Const OP_NOT As Long = 51
Public Const OP_LEN As Long = 52
Public Const OP_CONCAT As Long = 53
Public Const OP_CLOSE As Long = 54
Public Const OP_TBC As Long = 55
Public Const OP_JMP As Long = 56
Public Const OP_EQ As Long = 57
Public Const OP_LT As Long = 58
Public Const OP_LE As Long = 59
Public Const OP_EQK As Long = 60
Public Const OP_EQI As Long = 61
Public Const OP_LTI As Long = 62
Public Const OP_LEI As Long = 63
Public Const OP_GTI As Long = 64
Public Const OP_GEI As Long = 65
Public Const OP_TEST As Long = 66
Public Const OP_TESTSET As Long = 67
Public Const OP_CALL As Long = 68
Public Const OP_TAILCALL As Long = 69
Public Const OP_RETURN As Long = 70
Public Const OP_RETURN0 As Long = 71
Public Const OP_RETURN1 As Long = 72
Public Const OP_FORLOOP As Long = 73
Public Const OP_FORPREP As Long = 74
Public Const OP_TFORPREP As Long = 75
Public Const OP_TFORCALL As Long = 76
Public Const OP_TFORLOOP As Long = 77
Public Const OP_SETLIST As Long = 78
Public Const OP_CLOSURE As Long = 79
Public Const OP_VARARG As Long = 80
Public Const OP_VARARGPREP As Long = 81
Public Const OP_EXTRAARG As Long = 82

Public Const NUM_OPCODES As Long = OP_EXTRAARG + 1

'--- instruction formats (lopcodes.h:32) --------------------------------------
Public Const iABC As Long = 0
Public Const iABx As Long = 1
Public Const iAsBx As Long = 2
Public Const iAx As Long = 3
Public Const isJ As Long = 4

'--- luaP_opmodes[] -----------------------------------------------------------
' lopcodes.c:18  const lu_byte luaP_opmodes[NUM_OPCODES]
' Each byte is opmode(mm,ot,it,t,a,m) from lopcodes.c; stored in source order.
Private Const OPCODES_HEX As String = _
    "080A0A0909080808080800080808080000000008080808080808080808080808080808080808080808080808080880808008080808080000041010101010101010101018686820000009090100092009482803"

Private m_opmodes(0 To NUM_OPCODES - 1) As Byte
Private m_opnames(0 To NUM_OPCODES - 1) As String
Private m_opcodesReady As Boolean

' Expands OPCODES_HEX and the lopnames.h table. Idempotent.
Public Sub OpCodesInit()
    Dim i As Long

    For i = 0 To NUM_OPCODES - 1
        m_opmodes(i) = CByte(Val("&H" & Mid$(OPCODES_HEX, i * 2 + 1, 2)))
    Next i

    ' lopnames.h:15 (ORDER OP), in the same order as the OpCode enumeration.
    m_opnames(0) = "MOVE"
    m_opnames(1) = "LOADI"
    m_opnames(2) = "LOADF"
    m_opnames(3) = "LOADK"
    m_opnames(4) = "LOADKX"
    m_opnames(5) = "LOADFALSE"
    m_opnames(6) = "LFALSESKIP"
    m_opnames(7) = "LOADTRUE"
    m_opnames(8) = "LOADNIL"
    m_opnames(9) = "GETUPVAL"
    m_opnames(10) = "SETUPVAL"
    m_opnames(11) = "GETTABUP"
    m_opnames(12) = "GETTABLE"
    m_opnames(13) = "GETI"
    m_opnames(14) = "GETFIELD"
    m_opnames(15) = "SETTABUP"
    m_opnames(16) = "SETTABLE"
    m_opnames(17) = "SETI"
    m_opnames(18) = "SETFIELD"
    m_opnames(19) = "NEWTABLE"
    m_opnames(20) = "SELF"
    m_opnames(21) = "ADDI"
    m_opnames(22) = "ADDK"
    m_opnames(23) = "SUBK"
    m_opnames(24) = "MULK"
    m_opnames(25) = "MODK"
    m_opnames(26) = "POWK"
    m_opnames(27) = "DIVK"
    m_opnames(28) = "IDIVK"
    m_opnames(29) = "BANDK"
    m_opnames(30) = "BORK"
    m_opnames(31) = "BXORK"
    m_opnames(32) = "SHRI"
    m_opnames(33) = "SHLI"
    m_opnames(34) = "ADD"
    m_opnames(35) = "SUB"
    m_opnames(36) = "MUL"
    m_opnames(37) = "MOD"
    m_opnames(38) = "POW"
    m_opnames(39) = "DIV"
    m_opnames(40) = "IDIV"
    m_opnames(41) = "BAND"
    m_opnames(42) = "BOR"
    m_opnames(43) = "BXOR"
    m_opnames(44) = "SHL"
    m_opnames(45) = "SHR"
    m_opnames(46) = "MMBIN"
    m_opnames(47) = "MMBINI"
    m_opnames(48) = "MMBINK"
    m_opnames(49) = "UNM"
    m_opnames(50) = "BNOT"
    m_opnames(51) = "NOT"
    m_opnames(52) = "LEN"
    m_opnames(53) = "CONCAT"
    m_opnames(54) = "CLOSE"
    m_opnames(55) = "TBC"
    m_opnames(56) = "JMP"
    m_opnames(57) = "EQ"
    m_opnames(58) = "LT"
    m_opnames(59) = "LE"
    m_opnames(60) = "EQK"
    m_opnames(61) = "EQI"
    m_opnames(62) = "LTI"
    m_opnames(63) = "LEI"
    m_opnames(64) = "GTI"
    m_opnames(65) = "GEI"
    m_opnames(66) = "TEST"
    m_opnames(67) = "TESTSET"
    m_opnames(68) = "CALL"
    m_opnames(69) = "TAILCALL"
    m_opnames(70) = "RETURN"
    m_opnames(71) = "RETURN0"
    m_opnames(72) = "RETURN1"
    m_opnames(73) = "FORLOOP"
    m_opnames(74) = "FORPREP"
    m_opnames(75) = "TFORPREP"
    m_opnames(76) = "TFORCALL"
    m_opnames(77) = "TFORLOOP"
    m_opnames(78) = "SETLIST"
    m_opnames(79) = "CLOSURE"
    m_opnames(80) = "VARARG"
    m_opnames(81) = "VARARGPREP"
    m_opnames(82) = "EXTRAARG"

    m_opcodesReady = True
End Sub

' luac.c:354 reads opnames[o]. The array is NULL-terminated in lopnames.h;
' OpName returns "" for an out-of-range opcode.
Public Function OpName(ByVal o As Long) As String
    If Not m_opcodesReady Then OpCodesInit
    If o < 0 Or o >= NUM_OPCODES Then
        OpName = ""
    Else
        OpName = m_opnames(o)
    End If
End Function

'--- luaP_opmodes accessors (lopcodes.h:383-393) ------------------------------
Private Function OpModeByte(ByVal m As Long) As Long
    If Not m_opcodesReady Then OpCodesInit
    OpModeByte = m_opmodes(m)
End Function

' #define getOpMode(m) (cast(enum OpMode, luaP_opmodes[m] & 7))
Public Function getOpMode(ByVal m As Long) As Long
    getOpMode = OpModeByte(m) And 7
End Function

' #define testAMode(m) (luaP_opmodes[m] & (1 << 3))
Public Function testAMode(ByVal m As Long) As Boolean
    testAMode = (OpModeByte(m) And 8) <> 0
End Function

' #define testTMode(m) (luaP_opmodes[m] & (1 << 4))
Public Function testTMode(ByVal m As Long) As Boolean
    testTMode = (OpModeByte(m) And 16) <> 0
End Function

' #define testITMode(m) (luaP_opmodes[m] & (1 << 5))
Public Function testITMode(ByVal m As Long) As Boolean
    testITMode = (OpModeByte(m) And 32) <> 0
End Function

' #define testOTMode(m) (luaP_opmodes[m] & (1 << 6))
Public Function testOTMode(ByVal m As Long) As Boolean
    testOTMode = (OpModeByte(m) And 64) <> 0
End Function

' #define testMMMode(m) (luaP_opmodes[m] & (1 << 7))
Public Function testMMMode(ByVal m As Long) As Boolean
    testMMMode = (OpModeByte(m) And 128) <> 0
End Function

'--- masks (lopcodes.h:105-108) ------------------------------------------------
' #define MASK1(n,p) ((~((~(Instruction)0)<<(n)))<<(p))
' With 32-bit unsigned arithmetic, ~(~0 << n) is the low n bits set.
Public Function MASK1(ByVal n As Long, ByVal p As Long) As Long
    Dim low As Long
    If n <= 0 Then
        low = 0
    ElseIf n >= 32 Then
        low = -1
    Else
        low = Pow2(n) - 1
    End If
    MASK1 = U32Shl(low, p)
End Function

' #define MASK0(n,p) (~MASK1(n,p))
Public Function MASK0(ByVal n As Long, ByVal p As Long) As Long
    MASK0 = Not MASK1(n, p)
End Function

'--- instruction field access (lopcodes.h:114-171) -----------------------------
' #define GET_OPCODE(i) (cast(OpCode, ((i)>>POS_OP) & MASK1(SIZE_OP,0)))
Public Function GET_OPCODE(ByVal i As Long) As Long
    GET_OPCODE = i And &H7F
End Function

' #define SET_OPCODE(i,o) ((i) = (((i)&MASK0(SIZE_OP,POS_OP)) | \
'                         ((cast(Instruction, o)<<POS_OP)&MASK1(SIZE_OP,POS_OP))))
Public Sub SET_OPCODE(ByRef i As Long, ByVal o As Long)
    setarg i, o, POS_OP, SIZE_OP
End Sub

' #define checkopm(i,m) (getOpMode(GET_OPCODE(i)) == m)
' check_exp in a release build evaluates to its second argument, so the
' GETARG_* functions below simply extract the field.
Public Function checkopm(ByVal i As Long, ByVal m As Long) As Boolean
    checkopm = (getOpMode(GET_OPCODE(i)) = m)
End Function

' #define getarg(i,pos,size) (cast_int(((i)>>(pos)) & MASK1(size,0)))
Public Function getarg(ByVal i As Long, ByVal pos As Long, ByVal size As Long) As Long
    getarg = U32Shr(i, pos) And MASK1(size, 0)
End Function

' #define setarg(i,v,pos,size) ((i) = (((i)&MASK0(size,pos)) | \
'                ((cast(Instruction, v)<<pos)&MASK1(size,pos))))
Public Sub setarg(ByRef i As Long, ByVal v As Long, ByVal pos As Long, ByVal size As Long)
    i = (i And MASK0(size, pos)) Or (U32Shl(v, pos) And MASK1(size, pos))
End Sub

' #define GETARG_A(i) getarg(i, POS_A, SIZE_A)
' Bits 7..14. Clearing bit 31 makes the value non-negative, so '\' is an
' exact logical shift instead of a truncating signed division.
Public Function GETARG_A(ByVal i As Long) As Long
    GETARG_A = (i And &H7FFFFF80) \ 128 And &HFF
End Function

' #define SETARG_A(i,v) setarg(i, v, POS_A, SIZE_A)
Public Sub SETARG_A(ByRef i As Long, ByVal v As Long)
    setarg i, v, POS_A, SIZE_A
End Sub

' #define GETARG_B(i) check_exp(checkopm(i, iABC), getarg(i, POS_B, SIZE_B))
Public Function GETARG_B(ByVal i As Long) As Long
    GETARG_B = (i And &H7FFF0000) \ 65536 And &HFF
End Function

' #define GETARG_sB(i) sC2int(GETARG_B(i))
Public Function GETARG_sB(ByVal i As Long) As Long
    GETARG_sB = GETARG_B(i) - OFFSET_sC
End Function

' #define SETARG_B(i,v) setarg(i, v, POS_B, SIZE_B)
Public Sub SETARG_B(ByRef i As Long, ByVal v As Long)
    setarg i, v, POS_B, SIZE_B
End Sub

' #define GETARG_C(i) check_exp(checkopm(i, iABC), getarg(i, POS_C, SIZE_C))
Public Function GETARG_C(ByVal i As Long) As Long
    GETARG_C = ((i And &H7FFFFFFF) \ 16777216) Or ((i < 0) And 128)
End Function

' #define GETARG_sC(i) sC2int(GETARG_C(i))
Public Function GETARG_sC(ByVal i As Long) As Long
    GETARG_sC = GETARG_C(i) - OFFSET_sC
End Function

' #define SETARG_C(i,v) setarg(i, v, POS_C, SIZE_C)
Public Sub SETARG_C(ByRef i As Long, ByVal v As Long)
    setarg i, v, POS_C, SIZE_C
End Sub

' #define TESTARG_k(i) check_exp(checkopm(i, iABC), cast_int((i) & (1u << POS_k)))
Public Function TESTARG_k(ByVal i As Long) As Long
    TESTARG_k = i And &H8000&
End Function

' #define GETARG_k(i) check_exp(checkopm(i, iABC), getarg(i, POS_k, 1))
Public Function GETARG_k(ByVal i As Long) As Long
    GETARG_k = (i And &H8000&) \ &H8000&
End Function

' #define SETARG_k(i,v) setarg(i, v, POS_k, 1)
Public Sub SETARG_k(ByRef i As Long, ByVal v As Long)
    setarg i, v, POS_k, 1
End Sub

' #define GETARG_Bx(i) check_exp(checkopm(i, iABx), getarg(i, POS_Bx, SIZE_Bx))
Public Function GETARG_Bx(ByVal i As Long) As Long
    GETARG_Bx = ((i And &H7FFFFFFF) \ 32768) Or ((i < 0) And &H10000&)
End Function

' #define SETARG_Bx(i,v) setarg(i, v, POS_Bx, SIZE_Bx)
Public Sub SETARG_Bx(ByRef i As Long, ByVal v As Long)
    setarg i, v, POS_Bx, SIZE_Bx
End Sub

' #define GETARG_Ax(i) check_exp(checkopm(i, iAx), getarg(i, POS_Ax, SIZE_Ax))
Public Function GETARG_Ax(ByVal i As Long) As Long
    GETARG_Ax = ((i And &H7FFFFFFF) \ 128) Or ((i < 0) And &H1000000&)
End Function

' #define SETARG_Ax(i,v) setarg(i, v, POS_Ax, SIZE_Ax)
Public Sub SETARG_Ax(ByRef i As Long, ByVal v As Long)
    setarg i, v, POS_Ax, SIZE_Ax
End Sub

' #define GETARG_sBx(i) check_exp(checkopm(i, iAsBx), \
'                                 getarg(i, POS_Bx, SIZE_Bx) - OFFSET_sBx)
Public Function GETARG_sBx(ByVal i As Long) As Long
    GETARG_sBx = getarg(i, POS_Bx, SIZE_Bx) - OFFSET_sBx
End Function

' #define SETARG_sBx(i,b) SETARG_Bx((i), cast_uint((b)+OFFSET_sBx))
Public Sub SETARG_sBx(ByRef i As Long, ByVal b As Long)
    SETARG_Bx i, b + OFFSET_sBx
End Sub

' #define GETARG_sJ(i) check_exp(checkopm(i, isJ), \
'                                 getarg(i, POS_sJ, SIZE_sJ) - OFFSET_sJ)
Public Function GETARG_sJ(ByVal i As Long) As Long
    GETARG_sJ = GETARG_Ax(i) - OFFSET_sJ
End Function

' #define SETARG_sJ(i,j) setarg(i, cast_uint((j)+OFFSET_sJ), POS_sJ, SIZE_sJ)
Public Sub SETARG_sJ(ByRef i As Long, ByVal j As Long)
    setarg i, j + OFFSET_sJ, POS_sJ, SIZE_sJ
End Sub

'--- int2sC / sC2int (lopcodes.h:100-101) -------------------------------------
Public Function int2sC(ByVal i As Long) As Long
    int2sC = i + OFFSET_sC
End Function

Public Function sC2int(ByVal i As Long) As Long
    sC2int = i - OFFSET_sC
End Function

'--- instruction builders (lopcodes.h:156-171) --------------------------------
' #define CREATE_ABCk(o,a,b,c,k) ((cast(Instruction, o)<<POS_OP) \
'             | (cast(Instruction, a)<<POS_A) \
'             | (cast(Instruction, b)<<POS_B) \
'             | (cast(Instruction, c)<<POS_C) \
'             | (cast(Instruction, k)<<POS_k))
Public Function CREATE_ABCk(ByVal o As Long, ByVal a As Long, ByVal b As Long, _
                            ByVal c As Long, ByVal k As Long) As Long
    CREATE_ABCk = U32Shl(o, POS_OP) Or U32Shl(a, POS_A) Or U32Shl(b, POS_B) _
                  Or U32Shl(c, POS_C) Or U32Shl(k, POS_k)
End Function

' #define CREATE_ABx(o,a,bc) ((cast(Instruction, o)<<POS_OP) \
'             | (cast(Instruction, a)<<POS_A) \
'             | (cast(Instruction, bc)<<POS_Bx))
Public Function CREATE_ABx(ByVal o As Long, ByVal a As Long, ByVal bc As Long) As Long
    CREATE_ABx = U32Shl(o, POS_OP) Or U32Shl(a, POS_A) Or U32Shl(bc, POS_Bx)
End Function

' #define CREATE_Ax(o,a) ((cast(Instruction, o)<<POS_OP) \
'             | (cast(Instruction, a)<<POS_Ax))
Public Function CREATE_Ax(ByVal o As Long, ByVal a As Long) As Long
    CREATE_Ax = U32Shl(o, POS_OP) Or U32Shl(a, POS_Ax)
End Function

' #define CREATE_sJ(o,j,k) ((cast(Instruction, o) << POS_OP) \
'             | (cast(Instruction, j) << POS_sJ) \
'             | (cast(Instruction, k) << POS_k))
Public Function CREATE_sJ(ByVal o As Long, ByVal j As Long, ByVal k As Long) As Long
    CREATE_sJ = U32Shl(o, POS_OP) Or U32Shl(j, POS_sJ) Or U32Shl(k, POS_k)
End Function

'--- "out top" / "in top" tests (lopcodes.h:390-396) --------------------------
' #define isOT(i) ((testOTMode(GET_OPCODE(i)) && GETARG_C(i) == 0) || \
'                   GET_OPCODE(i) == OP_TAILCALL)
Public Function isOT(ByVal i As Long) As Boolean
    Dim o As Long
    o = GET_OPCODE(i)
    isOT = (testOTMode(o) And (GETARG_C(i) = 0)) Or (o = OP_TAILCALL)
End Function

' #define isIT(i) (testITMode(GET_OPCODE(i)) && GETARG_B(i) == 0)
Public Function isIT(ByVal i As Long) As Boolean
    isIT = testITMode(GET_OPCODE(i)) And (GETARG_B(i) = 0)
End Function
