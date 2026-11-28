Attribute VB_Name = "mCode"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\lcode.c (1875 lines)
' Header : lcode.h
' Role   : Code generator (AST -> bytecode), constant folding
' Status : COMPLETE (pending an exercising parser; unit-level paths verified)
'
' Do not rename this module: the translation ledger and the porting guide
' reference it by this name. Keep the C function names (VB6 is case-insensitive).
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'===============================================================================
Option Explicit

'--- expression kinds (lparser.h enum expkind) ----------------------------------
Public Const VVOID As Long = 0
Public Const VNIL As Long = 1
Public Const VTRUE As Long = 2
Public Const VFALSE As Long = 3
Public Const VK As Long = 4
Public Const VKFLT As Long = 5
Public Const VKINT As Long = 6
Public Const VKSTR As Long = 7
Public Const VNONRELOC As Long = 8
Public Const VLOCAL As Long = 9
Public Const VUPVAL As Long = 10
Public Const VCONST As Long = 11
Public Const VINDEXED As Long = 12
Public Const VINDEXUP As Long = 13
Public Const VINDEXI As Long = 14
Public Const VINDEXSTR As Long = 15
Public Const VJMP As Long = 16
Public Const VRELOC As Long = 17
Public Const VCALL As Long = 18
Public Const VVARARG As Long = 19

'--- binary/unary operators (lcode.h) -------------------------------------------
Public Const OPR_ADD As Long = 0
Public Const OPR_SUB As Long = 1
Public Const OPR_MUL As Long = 2
Public Const OPR_MOD As Long = 3
Public Const OPR_POW As Long = 4
Public Const OPR_DIV As Long = 5
Public Const OPR_IDIV As Long = 6
Public Const OPR_BAND As Long = 7
Public Const OPR_BOR As Long = 8
Public Const OPR_BXOR As Long = 9
Public Const OPR_SHL As Long = 10
Public Const OPR_SHR As Long = 11
Public Const OPR_CONCAT As Long = 12
Public Const OPR_EQ As Long = 13
Public Const OPR_LT As Long = 14
Public Const OPR_LE As Long = 15
Public Const OPR_NE As Long = 16
Public Const OPR_GT As Long = 17
Public Const OPR_GE As Long = 18
Public Const OPR_AND As Long = 19
Public Const OPR_OR As Long = 20
Public Const OPR_NOBINOPR As Long = 21

Public Const OPR_MINUS As Long = 0
Public Const OPR_BNOT As Long = 1
Public Const OPR_NOT As Long = 2
Public Const OPR_LEN As Long = 3
Public Const OPR_NOUNOPR As Long = 4

Public Const NO_JUMP As Long = -1
Public Const MAXREGS As Long = 255
Public Const LIMLINEDIFF As Long = &H80
Public Const ABSLINEINFO As Long = -128
Public Const MAXIWTHABS As Long = 128

'--- module state ----------------------------------------------------------------
Private mInvalidInstruction As Long
Private mInvalidReady As Boolean
Private mStrLines As Long
Private mStrOpcodes As Long
Private mStrConstants As Long

'===============================================================================
' small helpers
'===============================================================================

Private Function fsProto(ByVal fs As Long) As Long
    fsProto = MemGetLong(fs + FS_F)
End Function

Private Function fsLex(ByVal fs As Long) As Long
    fsLex = MemGetLong(fs + FS_LS)
End Function

Private Function fsL(ByVal fs As Long) As Long
    fsL = MemGetLong(fsLex(fs) + LEX_L)
End Function

' getinstruction(fs,e) = &fs->f->code[e->u.info]
Private Function instrPtr(ByVal fs As Long, ByVal e As Long) As Long
    instrPtr = MemGetLong(fsProto(fs) + P_CODE) + MemGetLong(e + EXP_U_INFO) * 4
End Function

' static const Instruction invalidinstruction = ~(Instruction)0
Private Function invalidInstructionPtr() As Long
    If Not mInvalidReady Then
        mInvalidInstruction = -1
        mInvalidReady = True
    End If
    invalidInstructionPtr = VarPtr(mInvalidInstruction)
End Function

Private Function strLinesPtr() As Long
    If mStrLines = 0 Then mStrLines = AllocCStringA("lines")
    strLinesPtr = mStrLines
End Function

Private Function strOpcodesPtr() As Long
    If mStrOpcodes = 0 Then mStrOpcodes = AllocCStringA("opcodes")
    strOpcodesPtr = mStrOpcodes
End Function

Private Function strConstantsPtr() As Long
    If mStrConstants = 0 Then mStrConstants = AllocCStringA("constants")
    strConstantsPtr = mStrConstants
End Function

' ls_byte is a signed char.
Private Function lineByteValue(ByVal b As Long) As Long
    If b >= 128 Then
        lineByteValue = b - 256
    Else
        lineByteValue = b
    End If
End Function

' #define hasjumps(e) ((e)->t != (e)->f)
Private Function hasjumps(ByVal e As Long) As Boolean
    hasjumps = (MemGetLong(e + EXP_T) <> MemGetLong(e + EXP_F))
End Function

'--- parser variable helpers (lparser.c) ----------------------------------------

' static Vardesc *getlocalvardesc (FuncState *fs, int vidx)
Private Function getlocalvardesc(ByVal fs As Long, ByVal vidx As Long) As Long
    Dim dyd As Long
    dyd = MemGetLong(fsLex(fs) + LEX_DYD)
    getlocalvardesc = MemGetLong(dyd + DD_ACTVAR_ARR) + _
                      (MemGetLong(fs + FS_FIRSTLOCAL) + vidx) * VD_SIZE
End Function

' static int reglevel (FuncState *fs, int nvar)
Private Function reglevel(ByVal fs As Long, ByVal nvar As Long) As Long
    Dim vd As Long
    Do While nvar > 0
        nvar = nvar - 1
        vd = getlocalvardesc(fs, nvar)
        If MemGetByte(vd + VD_KIND) <> 3 Then    ' RDKCTC = 3
            reglevel = MemGetByte(vd + VD_RIDX) + 1
            Exit Function
        End If
    Loop
    reglevel = 0                                  ' no variables in registers
End Function

' lparser.c:  int luaY_nvarstack (FuncState *fs)
Public Function luaY_nvarstack(ByVal fs As Long) As Long
    luaY_nvarstack = reglevel(fs, MemGetByte(fs + FS_NACTVAR))
End Function

'===============================================================================
' code generation
'===============================================================================

' lcode.c:47  l_noret luaK_semerror (LexState *ls, const char *msg)
Public Sub luaK_semerror(ByVal ls As Long, ByVal msg As String)
    MemPutLong ls + LEX_T, 0                     ' remove "near <token>"
    luaX_syntaxerror ls, msg
End Sub

'--- 64-bit expdesc helpers -----------------------------------------------------

Private Function expI64(ByVal e As Long) As Currency
    expI64 = I64From(MemGetLong(e + EXP_U_IVAL), MemGetLong(e + EXP_U_IVAL + 4))
End Function

Private Sub putExpI64(ByVal e As Long, ByVal v As Currency)
    MemPutLong e + EXP_U_IVAL, I64Lo(v)
    MemPutLong e + EXP_U_IVAL + 4, I64Hi(v)
End Sub

' lcode.c:57  static int tonumeral (const expdesc *e, TValue *v)
Private Function tonumeral(ByVal e As Long, ByVal v As Long) As Boolean
    If hasjumps(e) Then Exit Function            ' not a numeral
    Select Case MemGetLong(e + EXP_K)
        Case VKINT
            If v <> 0 Then setivalue64 v, expI64(e)
            tonumeral = True
        Case VKFLT
            If v <> 0 Then setfltvalue v, MemGetDouble(e + EXP_U_NVAL)
            tonumeral = True
    End Select
End Function

' lcode.c:75  static TValue *const2val (FuncState *fs, const expdesc *e)
Private Function const2val(ByVal fs As Long, ByVal e As Long) As Long
    Dim dyd As Long
    dyd = MemGetLong(fsLex(fs) + LEX_DYD)
    const2val = MemGetLong(dyd + DD_ACTVAR_ARR) + _
                MemGetLong(e + EXP_U_INFO) * VD_SIZE + VD_K
End Function

' lcode.c:85  int luaK_exp2const (FuncState *fs, const expdesc *e, TValue *v)
Public Function luaK_exp2const(ByVal fs As Long, ByVal e As Long, ByVal v As Long) As Boolean
    If hasjumps(e) Then Exit Function            ' not a constant
    Select Case MemGetLong(e + EXP_K)
        Case VFALSE
            setbfvalue v
            luaK_exp2const = True
        Case VTRUE
            setbtvalue v
            luaK_exp2const = True
        Case VNIL
            setnilvalue v
            luaK_exp2const = True
        Case VKSTR
            setsvalue fsL(fs), v, MemGetLong(e + EXP_U_STRVAL)
            luaK_exp2const = True
        Case VCONST
            setobj fsL(fs), v, const2val(fs, e)
            luaK_exp2const = True
        Case Else
            luaK_exp2const = tonumeral(e, v)
    End Select
End Function

' lcode.c:117  static Instruction *previousinstruction (FuncState *fs)
Private Function previousinstruction(ByVal fs As Long) As Long
    If MemGetLong(fs + FS_PC) > MemGetLong(fs + FS_LASTTARGET) Then
        previousinstruction = MemGetLong(fsProto(fs) + P_CODE) + _
                              (MemGetLong(fs + FS_PC) - 1) * 4
    Else
        previousinstruction = invalidInstructionPtr()  ' avoid wrong optimizations
    End If
End Function

' lcode.c:132  void luaK_nil (FuncState *fs, int from, int n)
Public Sub luaK_nil(ByVal fs As Long, ByVal pfrom As Long, ByVal n As Long)
    Dim l As Long
    Dim prev As Long
    Dim ins As Long
    Dim pfromPrev As Long
    Dim pl As Long

    l = pfrom + n - 1                           ' last register to set nil
    prev = previousinstruction(fs)
    ins = MemGetLong(prev)
    If GET_OPCODE(ins) = OP_LOADNIL Then        ' previous is LOADNIL?
        pfromPrev = GETARG_A(ins)               ' get previous range
        pl = pfromPrev + GETARG_B(ins)
        If (pfromPrev <= pfrom And pfrom <= pl + 1) Or _
           (pfrom <= pfromPrev And pfromPrev <= l + 1) Then  ' can connect both?
            If pfromPrev < pfrom Then pfrom = pfromPrev
            If pl > l Then l = pl
            SETARG_A ins, pfrom
            SETARG_B ins, l - pfrom
            MemPutLong prev, ins
            Exit Sub
        End If
    End If
    luaK_codeABCk fs, OP_LOADNIL, pfrom, n - 1, 0, 0  ' else no optimization
End Sub

' lcode.c:155  static int getjump (FuncState *fs, int pc)
Private Function getjump(ByVal fs As Long, ByVal pc As Long) As Long
    Dim offset As Long
    offset = GETARG_sJ(MemGetLong(MemGetLong(fsProto(fs) + P_CODE) + pc * 4))
    If offset = NO_JUMP Then
        getjump = NO_JUMP                     ' end of list
    Else
        getjump = (pc + 1) + offset           ' turn offset into absolute position
    End If
End Function

' lcode.c:168  static void fixjump (FuncState *fs, int pc, int dest)
Private Sub fixjump(ByVal fs As Long, ByVal pc As Long, ByVal dest As Long)
    Dim jmp As Long
    Dim offset As Long
    Dim ins As Long

    jmp = MemGetLong(fsProto(fs) + P_CODE) + pc * 4
    offset = dest - (pc + 1)
    If Not (-OFFSET_sJ <= offset And offset <= MAXARG_sJ - OFFSET_sJ) Then
        luaX_syntaxerror fsLex(fs), "control structure too long"
    End If
    ins = MemGetLong(jmp)
    SETARG_sJ ins, offset
    MemPutLong jmp, ins
End Sub

' lcode.c:182  void luaK_concat (FuncState *fs, int *l1, int l2)
Public Sub luaK_concat(ByVal fs As Long, ByRef l1 As Long, ByVal l2 As Long)
    Dim list As Long
    Dim nextj As Long
    If l2 = NO_JUMP Then Exit Sub                ' nothing to concatenate?
    If l1 = NO_JUMP Then
        l1 = l2                                  ' 'l1' points to 'l2'
    Else
        list = l1
        nextj = getjump(fs, list)
        Do While nextj <> NO_JUMP                ' find last element
            list = nextj
            nextj = getjump(fs, list)
        Loop
        fixjump fs, list, l2                     ' last element links to 'l2'
    End If
End Sub

' lcode.c:200  int luaK_jump (FuncState *fs)
Public Function luaK_jump(ByVal fs As Long) As Long
    luaK_jump = codesJ(fs, OP_JMP, NO_JUMP, 0)
End Function

' lcode.c:208  void luaK_ret (FuncState *fs, int first, int nret)
Public Sub luaK_ret(ByVal fs As Long, ByVal first As Long, ByVal nret As Long)
    Dim op As Long
    Select Case nret
        Case 0
            op = OP_RETURN0
        Case 1
            op = OP_RETURN1
        Case Else
            op = OP_RETURN
    End Select
    luaK_codeABCk fs, op, first, nret + 1, 0, 0
End Sub

' lcode.c:223  static int condjump (FuncState *fs, OpCode op, int A, int B, int C, int k)
Private Function condjump(ByVal fs As Long, ByVal op As Long, ByVal A As Long, _
                          ByVal B As Long, ByVal C As Long, ByVal k As Long) As Long
    luaK_codeABCk fs, op, A, B, C, k
    condjump = luaK_jump(fs)
End Function

' lcode.c:233  int luaK_getlabel (FuncState *fs)
Public Function luaK_getlabel(ByVal fs As Long) As Long
    MemPutLong fs + FS_LASTTARGET, MemGetLong(fs + FS_PC)
    luaK_getlabel = MemGetLong(fs + FS_PC)
End Function

' lcode.c:244  static Instruction *getjumpcontrol (FuncState *fs, int pc)
Private Function getjumpcontrol(ByVal fs As Long, ByVal pc As Long) As Long
    Dim pi As Long
    pi = MemGetLong(fsProto(fs) + P_CODE) + pc * 4
    If pc >= 1 Then
        If testTMode(GET_OPCODE(MemGetLong(pi - 4))) Then
            getjumpcontrol = pi - 4
            Exit Function
        End If
    End If
    getjumpcontrol = pi
End Function

' lcode.c:260  static int patchtestreg (FuncState *fs, int node, int reg)
Private Function patchtestreg(ByVal fs As Long, ByVal node As Long, ByVal reg As Long) As Long
    Dim ip As Long
    Dim ins As Long
    ip = getjumpcontrol(fs, node)
    ins = MemGetLong(ip)
    If GET_OPCODE(ins) <> OP_TESTSET Then Exit Function ' cannot patch
    If reg <> NO_REG And reg <> GETARG_B(ins) Then
        SETARG_A ins, reg
    Else
        ' no register to put value or register already has the value;
        ' change instruction to a simple test
        ins = CREATE_ABCk(OP_TEST, GETARG_B(ins), 0, 0, GETARG_k(ins))
    End If
    MemPutLong ip, ins
    patchtestreg = 1
End Function

' lcode.c:278  static void removevalues (FuncState *fs, int list)
Private Sub removevalues(ByVal fs As Long, ByVal list As Long)
    Do While list <> NO_JUMP
        patchtestreg fs, list, NO_REG
        list = getjump(fs, list)
    Loop
End Sub

' lcode.c:289  static void patchlistaux (FuncState *fs, int list, int vtarget,
'                                      int reg, int dtarget)
Private Sub patchlistaux(ByVal fs As Long, ByVal list As Long, ByVal vtarget As Long, _
                         ByVal reg As Long, ByVal dtarget As Long)
    Dim nextj As Long
    Do While list <> NO_JUMP
        nextj = getjump(fs, list)
        If patchtestreg(fs, list, reg) <> 0 Then
            fixjump fs, list, vtarget
        Else
            fixjump fs, list, dtarget            ' jump to default target
        End If
        list = nextj
    Loop
End Sub

' lcode.c:307  void luaK_patchlist (FuncState *fs, int list, int target)
Public Sub luaK_patchlist(ByVal fs As Long, ByVal list As Long, ByVal target As Long)
    patchlistaux fs, list, target, NO_REG, target
End Sub

' lcode.c:313  void luaK_patchtohere (FuncState *fs, int list)
Public Sub luaK_patchtohere(ByVal fs As Long, ByVal list As Long)
    Dim hr As Long
    hr = luaK_getlabel(fs)                       ' mark "here" as a jump target
    luaK_patchlist fs, list, hr
End Sub

' litcode.c:330  static void savelineinfo (FuncState *fs, Proto *f, int line)
Private Sub savelineinfo(ByVal fs As Long, ByVal f As Long, ByVal line As Long)
    Dim linedif As Long
    Dim pc As Long
    Dim iwth As Long
    Dim L As Long
    Dim p As Long
    Dim sz As Long
    Dim nals As Long

    linedif = line - MemGetLong(fs + FS_PREVIOUSLINE)
    pc = MemGetLong(fs + FS_PC) - 1              ' last instruction coded
    iwth = MemGetByte(fs + FS_IWTHABS)
    MemPutByte fs + FS_IWTHABS, iwth + 1
    If Abs(linedif) >= LIMLINEDIFF Or iwth >= MAXIWTHABS Then
        L = fsL(fs)
        nals = MemGetLong(fs + FS_NABSLINEINFO)
        sz = MemGetLong(f + P_SIZEAbslineinfo)
        MemPutLong f + P_ABSLINEINFO, luaM_growvector(L, MemGetLong(f + P_ABSLINEINFO), _
                        nals, VarPtr(sz), ALI_SIZE, MAX_INT, strLinesPtr())
        MemPutLong f + P_SIZEAbslineinfo, sz
        p = MemGetLong(f + P_ABSLINEINFO) + nals * ALI_SIZE
        MemPutLong p + ALI_PC, pc
        MemPutLong p + ALI_LINE, line
        MemPutLong fs + FS_NABSLINEINFO, nals + 1
        linedif = ABSLINEINFO                     ' signal absolute information
        MemPutByte fs + FS_IWTHABS, 1             ' restart counter
    End If
    L = fsL(fs)
    sz = MemGetLong(f + P_SIZELINEINFO)
    MemPutLong f + P_LINEINFO, luaM_growvector(L, MemGetLong(f + P_LINEINFO), _
                    pc, VarPtr(sz), 1, MAX_INT, strOpcodesPtr())
    MemPutLong f + P_SIZELINEINFO, sz
    MemPutByte MemGetLong(f + P_LINEINFO) + pc, linedif And &HFF
    MemPutLong fs + FS_PREVIOUSLINE, line        ' last line saved
End Sub

' lcode.c:354  static void removelastlineinfo (FuncState *fs)
Private Sub removelastlineinfo(ByVal fs As Long)
    Dim f As Long
    Dim pc As Long
    Dim b As Long
    f = fsProto(fs)
    pc = MemGetLong(fs + FS_PC) - 1
    b = MemGetByte(MemGetLong(f + P_LINEINFO) + pc)
    If b <> (ABSLINEINFO And &HFF) Then          ' relative line info?
        MemPutLong fs + FS_PREVIOUSLINE, _
                   MemGetLong(fs + FS_PREVIOUSLINE) - lineByteValue(b)
        MemPutByte fs + FS_IWTHABS, MemGetByte(fs + FS_IWTHABS) - 1
    Else                                         ' absolute line information
        MemPutLong fs + FS_NABSLINEINFO, MemGetLong(fs + FS_NABSLINEINFO) - 1
        MemPutByte fs + FS_IWTHABS, MAXIWTHABS + 1
    End If
End Sub

' lcode.c:373  static void removelastinstruction (FuncState *fs)
Private Sub removelastinstruction(ByVal fs As Long)
    removelastlineinfo fs
    MemPutLong fs + FS_PC, MemGetLong(fs + FS_PC) - 1
End Sub

' lcode.c:383  int luaK_code (FuncState *fs, Instruction i)
Public Function luaK_code(ByVal fs As Long, ByVal i As Long) As Long
    Dim f As Long
    Dim L As Long
    Dim pc As Long
    Dim sz As Long

    f = fsProto(fs)
    L = fsL(fs)
    pc = MemGetLong(fs + FS_PC)
    sz = MemGetLong(f + P_SIZECODE)
    MemPutLong f + P_CODE, luaM_growvector(L, MemGetLong(f + P_CODE), pc, _
                    VarPtr(sz), 4, MAX_INT, strOpcodesPtr())
    MemPutLong f + P_SIZECODE, sz
    MemPutLong MemGetLong(f + P_CODE) + pc * 4, i
    MemPutLong fs + FS_PC, pc + 1
    savelineinfo fs, f, MemGetLong(fsLex(fs) + LEX_LASTLINE)
    luaK_code = pc                              ' index of new instruction
End Function

' lcode.c:398  int luaK_codeABCk (FuncState *fs, OpCode o, int a, int b, int c, int k)
Public Function luaK_codeABCk(ByVal fs As Long, ByVal o As Long, ByVal a As Long, _
                              ByVal b As Long, ByVal c As Long, ByVal k As Long) As Long
    luaK_codeABCk = luaK_code(fs, CREATE_ABCk(o, a, b, c, k))
End Function

' lcode.c:409  int luaK_codeABx (FuncState *fs, OpCode o, int a, unsigned int bc)
Public Function luaK_codeABx(ByVal fs As Long, ByVal o As Long, ByVal a As Long, _
                             ByVal bc As Long) As Long
    luaK_codeABx = luaK_code(fs, CREATE_ABx(o, a, bc))
End Function

' lcode.c:419  static int codeAsBx (FuncState *fs, OpCode o, int a, int bc)
Private Function codeAsBx(ByVal fs As Long, ByVal o As Long, ByVal a As Long, _
                          ByVal bc As Long) As Long
    codeAsBx = luaK_code(fs, CREATE_ABx(o, a, bc + OFFSET_sBx))
End Function

' lcode.c:430  static int codesJ (FuncState *fs, OpCode o, int sj, int k)
Private Function codesJ(ByVal fs As Long, ByVal o As Long, ByVal sj As Long, _
                        ByVal k As Long) As Long
    codesJ = luaK_code(fs, CREATE_sJ(o, sj + OFFSET_sJ, k))
End Function

' lcode.c:441  static int codeextraarg (FuncState *fs, int a)
Private Function codeextraarg(ByVal fs As Long, ByVal a As Long) As Long
    codeextraarg = luaK_code(fs, CREATE_Ax(OP_EXTRAARG, a))
End Function

' lcode.c:452  static int luaK_codek (FuncState *fs, int reg, int k)
Private Function luaK_codek(ByVal fs As Long, ByVal reg As Long, ByVal k As Long) As Long
    If k <= MAXARG_Bx Then
        luaK_codek = luaK_codeABx(fs, OP_LOADK, reg, k)
    Else
        luaK_codek = luaK_codeABx(fs, OP_LOADKX, reg, 0)
        codeextraarg fs, k
    End If
End Function

' lcode.c:467  void luaK_checkstack (FuncState *fs, int n)
Public Sub luaK_checkstack(ByVal fs As Long, ByVal n As Long)
    Dim newstack As Long
    newstack = MemGetByte(fs + FS_FREEREG) + n
    If newstack > MemGetByte(fsProto(fs) + P_MAXSTACKSIZE) Then
        If newstack >= MAXREGS Then
            luaX_syntaxerror fsLex(fs), _
                "function or expression needs too many registers"
        End If
        MemPutByte fsProto(fs) + P_MAXSTACKSIZE, newstack And &HFF
    End If
End Sub

' lcode.c:481  void luaK_reserveregs (FuncState *fs, int n)
Public Sub luaK_reserveregs(ByVal fs As Long, ByVal n As Long)
    luaK_checkstack fs, n
    MemPutByte fs + FS_FREEREG, (MemGetByte(fs + FS_FREEREG) + n) And &HFF
End Sub

' lcode.c:492  static void freereg (FuncState *fs, int reg)
Private Sub freereg(ByVal fs As Long, ByVal reg As Long)
    If reg >= luaY_nvarstack(fs) Then
        MemPutByte fs + FS_FREEREG, MemGetByte(fs + FS_FREEREG) - 1
    End If
End Sub

' lcode.c:503  static void freeregs (FuncState *fs, int r1, int r2)
Private Sub freeregs(ByVal fs As Long, ByVal r1 As Long, ByVal r2 As Long)
    If r1 > r2 Then
        freereg fs, r1
        freereg fs, r2
    Else
        freereg fs, r2
        freereg fs, r1
    End If
End Sub

' lcode.c:518  static void freeexp (FuncState *fs, expdesc *e)
Private Sub freeexp(ByVal fs As Long, ByVal e As Long)
    If MemGetLong(e + EXP_K) = VNONRELOC Then
        freereg fs, MemGetLong(e + EXP_U_INFO)
    End If
End Sub

' lcode.c:528  static void freeexps (FuncState *fs, expdesc *e1, expdesc *e2)
Private Sub freeexps(ByVal fs As Long, ByVal e1 As Long, ByVal e2 As Long)
    Dim r1 As Long
    Dim r2 As Long
    r1 = -1
    r2 = -1
    If MemGetLong(e1 + EXP_K) = VNONRELOC Then r1 = MemGetLong(e1 + EXP_U_INFO)
    If MemGetLong(e2 + EXP_K) = VNONRELOC Then r2 = MemGetLong(e2 + EXP_U_INFO)
    freeregs fs, r1, r2
End Sub

' lcode.c:544  static int addk (FuncState *fs, TValue *key, TValue *v)
Private Function addk(ByVal fs As Long, ByVal key As Long, ByVal v As Long) As Long
    Dim L As Long
    Dim f As Long
    Dim h As Long
    Dim idx As Long
    Dim k As Long
    Dim oldsize As Long
    Dim sz As Long
    Dim val(0 To TV_SIZE - 1) As Byte

    L = fsL(fs)
    f = fsProto(fs)
    h = MemGetLong(fsLex(fs) + LEX_H)
    idx = luaH_get(h, key)                       ' query scanner table
    If ttisinteger(idx) Then                     ' is there an index there?
        k = ivalue(idx)
        If k < MemGetLong(fs + FS_NK) Then
            If ttypetag(MemGetLong(f + P_K) + k * TV_SIZE) = ttypetag(v) Then
                If luaV_equalobj(0, MemGetLong(f + P_K) + k * TV_SIZE, v) Then
                    addk = k                     ' reuse index
                    Exit Function
                End If
            End If
        End If
    End If
    ' constant not found; create a new entry
    oldsize = MemGetLong(f + P_SIZEK)
    k = MemGetLong(fs + FS_NK)
    setivalue VarPtr(val(0)), k
    luaH_finishset L, h, key, idx, VarPtr(val(0))
    sz = MemGetLong(f + P_SIZEK)
    MemPutLong f + P_K, luaM_growvector(L, MemGetLong(f + P_K), k, VarPtr(sz), _
                    TV_SIZE, MAXARG_Ax, strConstantsPtr())
    MemPutLong f + P_SIZEK, sz
    Do While oldsize < MemGetLong(f + P_SIZEK)
        setnilvalue MemGetLong(f + P_K) + oldsize * TV_SIZE
        oldsize = oldsize + 1
    Loop
    setobj L, MemGetLong(f + P_K) + k * TV_SIZE, v
    MemPutLong fs + FS_NK, MemGetLong(fs + FS_NK) + 1
    addk = k
End Function

' lcode.c:576  static int stringK (FuncState *fs, TString *s)
Private Function stringK(ByVal fs As Long, ByVal s As Long) As Long
    Dim o(0 To TV_SIZE - 1) As Byte
    setsvalue fsL(fs), VarPtr(o(0)), s
    stringK = addk(fs, VarPtr(o(0)), VarPtr(o(0)))
End Function

' lcode.c:586  static int luaK_intK (FuncState *fs, lua_Integer n)
Private Function luaK_intK(ByVal fs As Long, ByVal n As Currency) As Long
    Dim o(0 To TV_SIZE - 1) As Byte
    setivalue64 VarPtr(o(0)), n
    luaK_intK = addk(fs, VarPtr(o(0)), VarPtr(o(0)))
End Function

' lcode.c:603  static int luaK_numberK (FuncState *fs, lua_Number r)
Private Function luaK_numberK(ByVal fs As Long, ByVal r As Double) As Long
    Dim o(0 To TV_SIZE - 1) As Byte
    Dim kv(0 To TV_SIZE - 1) As Byte
    Dim ik As Long
    Dim q As Double
    Dim kk As Double

    setfltvalue VarPtr(o(0)), r
    If Not luaV_flttointeger(r, ik, F2Ieq) Then  ' not an integral value?
        luaK_numberK = addk(fs, VarPtr(o(0)), VarPtr(o(0)))
    Else                                         ' must build an alternative key
        q = l_ldexp(1#, -52)                     ' 2^(-DBL_MANT_DIG+1)
        If ik = 0 Then
            kk = q
        Else
            kk = r + r * q
        End If
        setfltvalue VarPtr(kv(0)), kk
        luaK_numberK = addk(fs, VarPtr(kv(0)), VarPtr(o(0)))
    End If
End Function

' lcode.c:626  static int boolF (FuncState *fs)
Private Function boolF(ByVal fs As Long) As Long
    Dim o(0 To TV_SIZE - 1) As Byte
    setbfvalue VarPtr(o(0))
    boolF = addk(fs, VarPtr(o(0)), VarPtr(o(0)))
End Function

' lcode.c:636  static int boolT (FuncState *fs)
Private Function boolT(ByVal fs As Long) As Long
    Dim o(0 To TV_SIZE - 1) As Byte
    setbtvalue VarPtr(o(0))
    boolT = addk(fs, VarPtr(o(0)), VarPtr(o(0)))
End Function

' lcode.c:646  static int nilK (FuncState *fs)
Private Function nilK(ByVal fs As Long) As Long
    Dim kk(0 To TV_SIZE - 1) As Byte
    Dim vv(0 To TV_SIZE - 1) As Byte
    Dim L As Long
    L = fsL(fs)
    setnilvalue VarPtr(vv(0))
    ' cannot use nil as key; use table itself to represent nil
    sethvalue L, VarPtr(kk(0)), MemGetLong(fsLex(fs) + LEX_H)
    nilK = addk(fs, VarPtr(kk(0)), VarPtr(vv(0)))
End Function

' lcode.c:660  static int fitsC (lua_Integer i)
Private Function fitsC(ByVal i As Long) As Boolean
    ' C: l_castS2U(i) + OFFSET_sC <= cast_uint(MAXARG_C)
    ' The addition must wrap modulo 2^32 (so negative values can fit).
    fitsC = U32Less(AddW32(i, OFFSET_sC), MAXARG_C + 1)
End Function

' lcode.c:668  static int fitsBx (lua_Integer i)
Private Function fitsBx(ByVal i As Long) As Boolean
    fitsBx = (-OFFSET_sBx <= i And i <= MAXARG_Bx - OFFSET_sBx)
End Function

Private Function fitsBx64(ByVal i As Currency) As Boolean
    If I64Cmp(i, I64FromLong(-OFFSET_sBx)) < 0 Then
        fitsBx64 = False
    ElseIf I64Cmp(i, I64FromLong(MAXARG_Bx - OFFSET_sBx)) > 0 Then
        fitsBx64 = False
    Else
        fitsBx64 = True
    End If
End Function

Private Function fitsC64(ByVal i As Currency) As Boolean
    fitsC64 = (I64UCmp(I64Add(i, I64FromLong(OFFSET_sC)), _
                       I64FromLong(MAXARG_C)) <= 0)
End Function

' lcode.c:673  void luaK_int (FuncState *fs, int reg, lua_Integer i)
Public Sub luaK_int(ByVal fs As Long, ByVal reg As Long, ByVal i As Currency)
    Dim k As Long
    If fitsBx64(i) Then
        codeAsBx fs, OP_LOADI, reg, I64Lo(i)
    Else
        k = luaK_intK(fs, i)
        luaK_codek fs, reg, k
    End If
End Sub

' lcode.c:681  static void luaK_float (FuncState *fs, int reg, lua_Number f)
Private Sub luaK_float(ByVal fs As Long, ByVal reg As Long, ByVal f As Double)
    Dim fi As Currency
    Dim k As Long
    If luaV_flttointeger64(f, fi, F2Ieq) And fitsBx64(fi) Then
        codeAsBx fs, OP_LOADF, reg, I64Lo(fi)
    Else
        k = luaK_numberK(fs, f)
        luaK_codek fs, reg, k
    End If
End Sub

' lcode.c:693  static void const2exp (TValue *v, expdesc *e)
Private Sub const2exp(ByVal v As Long, ByVal e As Long)
    Select Case ttypetag(v)
        Case LUA_VNUMINT
            MemPutLong e + EXP_K, VKINT
            putExpI64 e, ivalue64(v)
        Case LUA_VNUMFLT
            MemPutLong e + EXP_K, VKFLT
            MemPutDouble e + EXP_U_NVAL, fltvalue(v)
        Case LUA_VFALSE
            MemPutLong e + EXP_K, VFALSE
        Case LUA_VTRUE
            MemPutLong e + EXP_K, VTRUE
        Case LUA_VNIL
            MemPutLong e + EXP_K, VNIL
        Case LUA_VSHRSTR, LUA_VLNGSTR
            MemPutLong e + EXP_K, VKSTR
            MemPutLong e + EXP_U_STRVAL, tsvalue(v)
    End Select
End Sub

' lcode.c:722  void luaK_setreturns (FuncState *fs, expdesc *e, int nresults)
Public Sub luaK_setreturns(ByVal fs As Long, ByVal e As Long, ByVal nresults As Long)
    Dim pc As Long
    Dim ins As Long
    pc = instrPtr(fs, e)
    ins = MemGetLong(pc)
    If MemGetLong(e + EXP_K) = VCALL Then        ' open function call?
        SETARG_C ins, nresults + 1
        MemPutLong pc, ins
    Else
        SETARG_C ins, nresults + 1
        SETARG_A ins, MemGetByte(fs + FS_FREEREG)
        MemPutLong pc, ins
        luaK_reserveregs fs, 1
    End If
End Sub

' lcode.c:738  static void str2K (FuncState *fs, expdesc *e)
Private Sub str2K(ByVal fs As Long, ByVal e As Long)
    Dim s As Long
    s = MemGetLong(e + EXP_U_STRVAL)
    MemPutLong e + EXP_U_INFO, stringK(fs, s)
    MemPutLong e + EXP_K, VK
End Sub

' lcode.c:755  void luaK_setoneret (FuncState *fs, expdesc *e)
Public Sub luaK_setoneret(ByVal fs As Long, ByVal e As Long)
    Dim pc As Long
    Dim ins As Long
    If MemGetLong(e + EXP_K) = VCALL Then        ' open function call?
        pc = instrPtr(fs, e)
        ins = MemGetLong(pc)
        MemPutLong e + EXP_K, VNONRELOC        ' result has fixed position
        MemPutLong e + EXP_U_INFO, GETARG_A(ins)
    ElseIf MemGetLong(e + EXP_K) = VVARARG Then
        pc = instrPtr(fs, e)
        ins = MemGetLong(pc)
        SETARG_C ins, 2
        MemPutLong pc, ins
        MemPutLong e + EXP_K, VRELOC           ' can relocate its result
    End If
End Sub

' lcode.c:773  void luaK_dischargevars (FuncState *fs, expdesc *e)
Public Sub luaK_dischargevars(ByVal fs As Long, ByVal e As Long)
    Dim t As Long
    Dim ix As Long
    Dim temp As Long
    Dim tv As Long
    Select Case MemGetLong(e + EXP_K)
        Case VCONST
            tv = const2val(fs, e)
            const2exp tv, e
        Case VLOCAL                            ' already in a register
            temp = MemGetByte(e + EXP_U_VAR_RIDX)
            MemPutLong e + EXP_U_INFO, temp    ' values overlap; assign after read
            MemPutLong e + EXP_K, VNONRELOC
        Case VUPVAL                            ' move value to a pending register
            tv = MemGetLong(e + EXP_U_INFO)
            MemPutLong e + EXP_U_INFO, luaK_codeABCk(fs, OP_GETUPVAL, 0, tv, 0, 0)
            MemPutLong e + EXP_K, VRELOC
        Case VINDEXUP
            t = MemGetByte(e + EXP_U_IND_T)
            ix = MemGetShort(e + EXP_U_IND_IDX)
            MemPutLong e + EXP_U_INFO, luaK_codeABCk(fs, OP_GETTABUP, 0, t, ix, 0)
            MemPutLong e + EXP_K, VRELOC
        Case VINDEXI
            t = MemGetByte(e + EXP_U_IND_T)
            ix = MemGetShort(e + EXP_U_IND_IDX)
            freereg fs, t
            MemPutLong e + EXP_U_INFO, luaK_codeABCk(fs, OP_GETI, 0, t, ix, 0)
            MemPutLong e + EXP_K, VRELOC
        Case VINDEXSTR
            t = MemGetByte(e + EXP_U_IND_T)
            ix = MemGetShort(e + EXP_U_IND_IDX)
            freereg fs, t
            MemPutLong e + EXP_U_INFO, luaK_codeABCk(fs, OP_GETFIELD, 0, t, ix, 0)
            MemPutLong e + EXP_K, VRELOC
        Case VINDEXED
            t = MemGetByte(e + EXP_U_IND_T)
            ix = MemGetShort(e + EXP_U_IND_IDX)
            freeregs fs, t, ix
            MemPutLong e + EXP_U_INFO, luaK_codeABCk(fs, OP_GETTABLE, 0, t, ix, 0)
            MemPutLong e + EXP_K, VRELOC
        Case VVARARG, VCALL
            luaK_setoneret fs, e
    End Select
End Sub

' lcode.c:827  static void discharge2reg (FuncState *fs, expdesc *e, int reg)
Private Sub discharge2reg(ByVal fs As Long, ByVal e As Long, ByVal reg As Long)
    Dim pc As Long
    Dim ins As Long
    luaK_dischargevars fs, e
    Select Case MemGetLong(e + EXP_K)
        Case VNIL
            luaK_nil fs, reg, 1
        Case VFALSE
            luaK_codeABCk fs, OP_LOADFALSE, reg, 0, 0, 0
        Case VTRUE
            luaK_codeABCk fs, OP_LOADTRUE, reg, 0, 0, 0
        Case VKSTR
            str2K fs, e
            luaK_codek fs, reg, MemGetLong(e + EXP_U_INFO)
        Case VK
            luaK_codek fs, reg, MemGetLong(e + EXP_U_INFO)
        Case VKFLT
            luaK_float fs, reg, MemGetDouble(e + EXP_U_NVAL)
        Case VKINT
            luaK_int fs, reg, expI64(e)
        Case VRELOC
            pc = instrPtr(fs, e)
            ins = MemGetLong(pc)
            SETARG_A ins, reg                 ' instruction puts result in 'reg'
            MemPutLong pc, ins
        Case VNONRELOC
            If reg <> MemGetLong(e + EXP_U_INFO) Then
                luaK_codeABCk fs, OP_MOVE, reg, MemGetLong(e + EXP_U_INFO), 0, 0
            End If
        Case Else
            Exit Sub                          ' VJMP: nothing to do
    End Select
    MemPutLong e + EXP_U_INFO, reg
    MemPutLong e + EXP_K, VNONRELOC
End Sub

' lcode.c:882  static void discharge2anyreg (FuncState *fs, expdesc *e)
Private Sub discharge2anyreg(ByVal fs As Long, ByVal e As Long)
    If MemGetLong(e + EXP_K) <> VNONRELOC Then   ' no fixed register yet?
        luaK_reserveregs fs, 1                   ' get a register
        discharge2reg fs, e, MemGetByte(fs + FS_FREEREG) - 1
    End If
End Sub

' lcode.c:890  static int code_loadbool (FuncState *fs, int A, OpCode op)
Private Function code_loadbool(ByVal fs As Long, ByVal A As Long, ByVal op As Long) As Long
    luaK_getlabel fs                             ' may be jump targets
    code_loadbool = luaK_codeABCk(fs, op, A, 0, 0, 0)
End Function

' lcode.c:900  static int need_value (FuncState *fs, int list)
Private Function need_value(ByVal fs As Long, ByVal list As Long) As Boolean
    Dim i As Long
    Do While list <> NO_JUMP
        i = MemGetLong(getjumpcontrol(fs, list))
        If GET_OPCODE(i) <> OP_TESTSET Then
            need_value = True
            Exit Function
        End If
        list = getjump(fs, list)
    Loop
End Function

' lcode.c:916  static void exp2reg (FuncState *fs, expdesc *e, int reg)
Private Sub exp2reg(ByVal fs As Long, ByVal e As Long, ByVal reg As Long)
    Dim final As Long
    Dim pf As Long
    Dim pt As Long
    Dim fj As Long
    Dim tv As Long

    discharge2reg fs, e, reg
    If MemGetLong(e + EXP_K) = VJMP Then          ' expression itself is a test?
        tv = MemGetLong(e + EXP_T)
        luaK_concat fs, tv, MemGetLong(e + EXP_U_INFO)
        MemPutLong e + EXP_T, tv
    End If
    If hasjumps(e) Then
        pf = NO_JUMP
        pt = NO_JUMP
        If need_value(fs, MemGetLong(e + EXP_T)) Or _
           need_value(fs, MemGetLong(e + EXP_F)) Then
            If MemGetLong(e + EXP_K) = VJMP Then
                fj = NO_JUMP
            Else
                fj = luaK_jump(fs)
            End If
            pf = code_loadbool(fs, reg, OP_LFALSESKIP)
            pt = code_loadbool(fs, reg, OP_LOADTRUE)
            luaK_patchtohere fs, fj
        End If
        final = luaK_getlabel(fs)
        patchlistaux fs, MemGetLong(e + EXP_F), final, reg, pf
        patchlistaux fs, MemGetLong(e + EXP_T), final, reg, pt
    End If
    MemPutLong e + EXP_F, NO_JUMP
    MemPutLong e + EXP_T, NO_JUMP
    MemPutLong e + EXP_U_INFO, reg
    MemPutLong e + EXP_K, VNONRELOC
End Sub

' lcode.c:944  void luaK_exp2nextreg (FuncState *fs, expdesc *e)
Public Sub luaK_exp2nextreg(ByVal fs As Long, ByVal e As Long)
    luaK_dischargevars fs, e
    freeexp fs, e
    luaK_reserveregs fs, 1
    exp2reg fs, e, MemGetByte(fs + FS_FREEREG) - 1
End Sub

' lcode.c:956  int luaK_exp2anyreg (FuncState *fs, expdesc *e)
Public Function luaK_exp2anyreg(ByVal fs As Long, ByVal e As Long) As Long
    luaK_dischargevars fs, e
    If MemGetLong(e + EXP_K) = VNONRELOC Then     ' already has a register?
        If Not hasjumps(e) Then
            luaK_exp2anyreg = MemGetLong(e + EXP_U_INFO)
            Exit Function
        End If
        If MemGetLong(e + EXP_U_INFO) >= luaY_nvarstack(fs) Then
            exp2reg fs, e, MemGetLong(e + EXP_U_INFO)
            luaK_exp2anyreg = MemGetLong(e + EXP_U_INFO)
            Exit Function
        End If
    End If
    luaK_exp2nextreg fs, e                        ' default: next free register
    luaK_exp2anyreg = MemGetLong(e + EXP_U_INFO)
End Function

' lcode.c:978  void luaK_exp2anyregup (FuncState *fs, expdesc *e)
Public Sub luaK_exp2anyregup(ByVal fs As Long, ByVal e As Long)
    If MemGetLong(e + EXP_K) <> VUPVAL Or hasjumps(e) Then
        luaK_exp2anyreg fs, e
    End If
End Sub

' lcode.c:988  void luaK_exp2val (FuncState *fs, expdesc *e)
Public Sub luaK_exp2val(ByVal fs As Long, ByVal e As Long)
    If MemGetLong(e + EXP_K) = VJMP Or hasjumps(e) Then
        luaK_exp2anyreg fs, e
    Else
        luaK_dischargevars fs, e
    End If
End Sub

' lcode.c:1000  static int luaK_exp2K (FuncState *fs, expdesc *e)
Private Function luaK_exp2K(ByVal fs As Long, ByVal e As Long) As Boolean
    Dim info As Long
    If hasjumps(e) Then Exit Function
    Select Case MemGetLong(e + EXP_K)             ' move constants to 'k'
        Case VTRUE
            info = boolT(fs)
        Case VFALSE
            info = boolF(fs)
        Case VNIL
            info = nilK(fs)
        Case VKINT
            info = luaK_intK(fs, expI64(e))
        Case VKFLT
            info = luaK_numberK(fs, MemGetDouble(e + EXP_U_NVAL))
        Case VKSTR
            info = stringK(fs, MemGetLong(e + EXP_U_STRVAL))
        Case VK
            info = MemGetLong(e + EXP_U_INFO)
        Case Else
            Exit Function                         ' not a constant
    End Select
    If info <= MAXINDEXRK Then                    ' fits in 'argC'?
        MemPutLong e + EXP_K, VK
        MemPutLong e + EXP_U_INFO, info
        luaK_exp2K = True
    End If
End Function

' lcode.c:1030  static int exp2RK (FuncState *fs, expdesc *e)
Private Function exp2RK(ByVal fs As Long, ByVal e As Long) As Boolean
    If luaK_exp2K(fs, e) Then
        exp2RK = True
    Else
        luaK_exp2anyreg fs, e
        exp2RK = False
    End If
End Function

' lcode.c:1040  static void codeABRK (FuncState *fs, OpCode o, int a, int b,
'                                       expdesc *ec)
Private Sub codeABRK(ByVal fs As Long, ByVal o As Long, ByVal a As Long, _
                     ByVal b As Long, ByVal ec As Long)
    Dim k As Long
    k = 0
    If exp2RK(fs, ec) Then k = 1
    luaK_codeABCk fs, o, a, b, MemGetLong(ec + EXP_U_INFO), k
End Sub

' lcode.c:1050  void luaK_storevar (FuncState *fs, expdesc *var, expdesc *ex)
Public Sub luaK_storevar(ByVal fs As Long, ByVal vr As Long, ByVal ex As Long)
    Dim ereg As Long
    Dim t As Long
    Dim ix As Long
    Select Case MemGetLong(vr + EXP_K)
        Case VLOCAL
            freeexp fs, ex
            exp2reg fs, ex, MemGetByte(vr + EXP_U_VAR_RIDX)
            Exit Sub
        Case VUPVAL
            ereg = luaK_exp2anyreg(fs, ex)
            luaK_codeABCk fs, OP_SETUPVAL, ereg, MemGetLong(vr + EXP_U_INFO), 0, 0
        Case VINDEXUP
            t = MemGetByte(vr + EXP_U_IND_T)
            ix = MemGetShort(vr + EXP_U_IND_IDX)
            codeABRK fs, OP_SETTABUP, t, ix, ex
        Case VINDEXI
            t = MemGetByte(vr + EXP_U_IND_T)
            ix = MemGetShort(vr + EXP_U_IND_IDX)
            codeABRK fs, OP_SETI, t, ix, ex
        Case VINDEXSTR
            t = MemGetByte(vr + EXP_U_IND_T)
            ix = MemGetShort(vr + EXP_U_IND_IDX)
            codeABRK fs, OP_SETFIELD, t, ix, ex
        Case VINDEXED
            t = MemGetByte(vr + EXP_U_IND_T)
            ix = MemGetShort(vr + EXP_U_IND_IDX)
            codeABRK fs, OP_SETTABLE, t, ix, ex
    End Select
    freeexp fs, ex
End Sub

' lcode.c:1087  void luaK_self (FuncState *fs, expdesc *e, expdesc *key)
Public Sub luaK_self(ByVal fs As Long, ByVal e As Long, ByVal key As Long)
    Dim ereg As Long
    luaK_exp2anyreg fs, e
    ereg = MemGetLong(e + EXP_U_INFO)             ' register where 'e' was placed
    freeexp fs, e
    MemPutLong e + EXP_U_INFO, MemGetByte(fs + FS_FREEREG)
    MemPutLong e + EXP_K, VNONRELOC
    luaK_reserveregs fs, 2                        ' function and 'self'
    codeABRK fs, OP_SELF, MemGetLong(e + EXP_U_INFO), ereg, key
    freeexp fs, key
End Sub

' lcode.c:1103  static void negatecondition (FuncState *fs, expdesc *e)
Private Sub negatecondition(ByVal fs As Long, ByVal e As Long)
    Dim pc As Long
    Dim ins As Long
    pc = getjumpcontrol(fs, MemGetLong(e + EXP_U_INFO))
    ins = MemGetLong(pc)
    SETARG_k ins, (GETARG_k(ins) Xor 1)
    MemPutLong pc, ins
End Sub

' lcode.c:1117  static int jumponcond (FuncState *fs, expdesc *e, int cond)
Private Function jumponcond(ByVal fs As Long, ByVal e As Long, ByVal cond As Long) As Long
    Dim ie As Long
    Dim k As Long

    If MemGetLong(e + EXP_K) = VRELOC Then
        ie = MemGetLong(instrPtr(fs, e))
        If GET_OPCODE(ie) = OP_NOT Then
            removelastinstruction fs             ' remove previous OP_NOT
            If cond <> 0 Then k = 0 Else k = 1
            jumponcond = condjump(fs, OP_TEST, GETARG_B(ie), 0, 0, k)
            Exit Function
        End If
    End If
    discharge2anyreg fs, e
    freeexp fs, e
    jumponcond = condjump(fs, OP_TESTSET, NO_REG, MemGetLong(e + EXP_U_INFO), 0, cond)
End Function

' lcode.c:1135  void luaK_goiftrue (FuncState *fs, expdesc *e)
Public Sub luaK_goiftrue(ByVal fs As Long, ByVal e As Long)
    Dim pc As Long
    Dim tv As Long
    luaK_dischargevars fs, e
    Select Case MemGetLong(e + EXP_K)
        Case VJMP
            negatecondition fs, e                ' jump when it is false
            pc = MemGetLong(e + EXP_U_INFO)
        Case VK, VKFLT, VKINT, VKSTR, VTRUE
            pc = NO_JUMP                         ' always true; do nothing
        Case Else
            pc = jumponcond(fs, e, 0)            ' jump when false
    End Select
    tv = MemGetLong(e + EXP_F)
    luaK_concat fs, tv, pc                       ' insert in false list
    MemPutLong e + EXP_F, tv
    luaK_patchtohere fs, MemGetLong(e + EXP_T)
    MemPutLong e + EXP_T, NO_JUMP
End Sub

' lcode.c:1162  void luaK_goiffalse (FuncState *fs, expdesc *e)
Public Sub luaK_goiffalse(ByVal fs As Long, ByVal e As Long)
    Dim pc As Long
    Dim tv As Long
    luaK_dischargevars fs, e
    Select Case MemGetLong(e + EXP_K)
        Case VJMP
            pc = MemGetLong(e + EXP_U_INFO)      ' already jump if true
        Case VNIL, VFALSE
            pc = NO_JUMP                         ' always false; do nothing
        Case Else
            pc = jumponcond(fs, e, 1)            ' jump if true
    End Select
    tv = MemGetLong(e + EXP_T)
    luaK_concat fs, tv, pc                       ' insert in 't' list
    MemPutLong e + EXP_T, tv
    luaK_patchtohere fs, MemGetLong(e + EXP_F)
    MemPutLong e + EXP_F, NO_JUMP
End Sub

' lcode.c:1188  static void codenot (FuncState *fs, expdesc *e)
Private Sub codenot(ByVal fs As Long, ByVal e As Long)
    Dim temp As Long
    Dim pc As Long
    Dim ins As Long
    Select Case MemGetLong(e + EXP_K)
        Case VNIL, VFALSE
            MemPutLong e + EXP_K, VTRUE
        Case VK, VKFLT, VKINT, VKSTR, VTRUE
            MemPutLong e + EXP_K, VFALSE
        Case VJMP
            negatecondition fs, e
        Case VRELOC, VNONRELOC
            discharge2anyreg fs, e
            freeexp fs, e
            pc = luaK_codeABCk(fs, OP_NOT, 0, MemGetLong(e + EXP_U_INFO), 0, 0)
            MemPutLong e + EXP_U_INFO, pc
            MemPutLong e + EXP_K, VRELOC
    End Select
    ' interchange true and false lists
    temp = MemGetLong(e + EXP_F)
    MemPutLong e + EXP_F, MemGetLong(e + EXP_T)
    MemPutLong e + EXP_T, temp
    removevalues fs, MemGetLong(e + EXP_F)       ' values useless when negated
    removevalues fs, MemGetLong(e + EXP_T)
End Sub

' lcode.c:1222  static int isKstr (FuncState *fs, expdesc *e)
Private Function isKstr(ByVal fs As Long, ByVal e As Long) As Boolean
    If MemGetLong(e + EXP_K) <> VK Then Exit Function
    If hasjumps(e) Then Exit Function
    If MemGetLong(e + EXP_U_INFO) > MAXARG_B Then Exit Function
    isKstr = ttisshrstring(MemGetLong(fsProto(fs) + P_K) + _
                           MemGetLong(e + EXP_U_INFO) * TV_SIZE)
End Function

' lcode.c:1230  static int isKint (expdesc *e)
Private Function isKint(ByVal e As Long) As Boolean
    isKint = (MemGetLong(e + EXP_K) = VKINT And Not hasjumps(e))
End Function

' lcode.c:1239  static int isCint (expdesc *e)
Private Function isCint(ByVal e As Long) As Boolean
    isCint = isKint(e) And (I64UCmp(expI64(e), I64FromLong(MAXARG_C)) <= 0)
End Function

' lcode.c:1248  static int isSCint (expdesc *e)
Private Function isSCint(ByVal e As Long) As Boolean
    isSCint = isKint(e) And fitsC64(expI64(e))
End Function

' lcode.c:1257  static int isSCnumber (expdesc *e, int *pi, int *isfloat)
Private Function isSCnumber(ByVal e As Long, ByRef pi As Long, ByRef isfloat As Long) As Boolean
    Dim i As Currency
    If MemGetLong(e + EXP_K) = VKINT Then
        i = expI64(e)
    ElseIf MemGetLong(e + EXP_K) = VKFLT And _
           luaV_flttointeger64(MemGetDouble(e + EXP_U_NVAL), i, F2Ieq) Then
        isfloat = 1
    Else
        Exit Function                            ' not a number
    End If
    If Not hasjumps(e) And fitsC64(i) Then
        pi = int2sC(I64Lo(i))
        isSCnumber = True
    End If
End Function

' lcode.c:1280  void luaK_indexed (FuncState *fs, expdesc *t, expdesc *k)
Public Sub luaK_indexed(ByVal fs As Long, ByVal t As Long, ByVal k As Long)
    Dim temp As Long
    If MemGetLong(k + EXP_K) = VKSTR Then str2K fs, k
    If MemGetLong(t + EXP_K) = VUPVAL And Not isKstr(fs, k) Then
        luaK_exp2anyreg fs, t                    ' put it in a register
    End If
    If MemGetLong(t + EXP_K) = VUPVAL Then
        temp = MemGetLong(t + EXP_U_INFO)        ' upvalue index
        MemPutByte t + EXP_U_IND_T, temp And &HFF
        MemPutShort t + EXP_U_IND_IDX, MemGetLong(k + EXP_U_INFO)
        MemPutLong t + EXP_K, VINDEXUP
    Else
        ' register index of the table
        If MemGetLong(t + EXP_K) = VLOCAL Then
            MemPutByte t + EXP_U_IND_T, MemGetByte(t + EXP_U_VAR_RIDX)
        Else
            MemPutByte t + EXP_U_IND_T, MemGetLong(t + EXP_U_INFO) And &HFF
        End If
        If isKstr(fs, k) Then
            MemPutShort t + EXP_U_IND_IDX, MemGetLong(k + EXP_U_INFO)
            MemPutLong t + EXP_K, VINDEXSTR
        ElseIf isCint(k) Then
            MemPutShort t + EXP_U_IND_IDX, I64Lo(expI64(k))
            MemPutLong t + EXP_K, VINDEXI
        Else
            MemPutShort t + EXP_U_IND_IDX, luaK_exp2anyreg(fs, k)
            MemPutLong t + EXP_K, VINDEXED
        End If
    End If
End Sub

' lcode.c:1318  static int validop (int op, TValue *v1, TValue *v2)
Private Function validop(ByVal op As Long, ByVal v1 As Long, ByVal v2 As Long) As Boolean
    Dim i As Currency
    Select Case op
        Case LUA_OPBAND, LUA_OPBOR, LUA_OPBXOR, LUA_OPSHL, LUA_OPSHR, LUA_OPBNOT
            validop = (luaV_tointegerns64(v1, i, LUA_FLOORN2I) And _
                       luaV_tointegerns64(v2, i, LUA_FLOORN2I))
        Case LUA_OPDIV, LUA_OPIDIV, LUA_OPMOD
            validop = (nvalue(v2) <> 0)
        Case Else
            validop = True
    End Select
End Function

' lcode.c:1337  static int constfolding (FuncState *fs, int op, expdesc *e1,
'                                          const expdesc *e2)
Private Function constfolding(ByVal fs As Long, ByVal op As Long, ByVal e1 As Long, _
                              ByVal e2 As Long) As Boolean
    Dim v1(0 To TV_SIZE - 1) As Byte
    Dim v2(0 To TV_SIZE - 1) As Byte
    Dim res(0 To TV_SIZE - 1) As Byte
    Dim n As Double

    If Not tonumeral(e1, VarPtr(v1(0))) Then Exit Function
    If Not tonumeral(e2, VarPtr(v2(0))) Then Exit Function
    If Not validop(op, VarPtr(v1(0)), VarPtr(v2(0))) Then Exit Function
    luaO_rawarith fsL(fs), op, VarPtr(v1(0)), VarPtr(v2(0)), VarPtr(res(0))
    If ttisinteger(VarPtr(res(0))) Then
        MemPutLong e1 + EXP_K, VKINT
        putExpI64 e1, ivalue64(VarPtr(res(0)))
    Else                                     ' neither NaN nor 0.0
        n = fltvalue(VarPtr(res(0)))
        If IsNaNValue(n) Then Exit Function
        If n = 0 Then Exit Function
        MemPutLong e1 + EXP_K, VKFLT
        MemPutDouble e1 + EXP_U_NVAL, n
    End If
    constfolding = True
End Function

' lcode.c:1361  l_sinline OpCode binopr2op (BinOpr opr, BinOpr baser, OpCode base)
Private Function binopr2op(ByVal opr As Long, ByVal baser As Long, ByVal base As Long) As Long
    binopr2op = (opr - baser) + base
End Function

' lcode.c:1372  l_sinline OpCode unopr2op (UnOpr opr)
Private Function unopr2op(ByVal opr As Long) As Long
    unopr2op = (opr - OPR_MINUS) + OP_UNM
End Function

' lcode.c:1381  l_sinline TMS binopr2TM (BinOpr opr)
Private Function binopr2TM(ByVal opr As Long) As Long
    binopr2TM = (opr - OPR_ADD) + TM_ADD
End Function

' lcode.c:1392  static void codeunexpval (FuncState *fs, OpCode op,
'                                        expdesc *e, int line)
Private Sub codeunexpval(ByVal fs As Long, ByVal op As Long, ByVal e As Long, _
                         ByVal line As Long)
    Dim r As Long
    r = luaK_exp2anyreg(fs, e)                   ' opcodes operate on registers
    freeexp fs, e
    MemPutLong e + EXP_U_INFO, luaK_codeABCk(fs, op, 0, r, 0, 0)
    MemPutLong e + EXP_K, VRELOC
    luaK_fixline fs, line
End Sub

' lcode.c:1407  static void finishbinexpval (FuncState *fs, expdesc *e1,
'                                            expdesc *e2, OpCode op, int v2,
'                                            int flip, int line, OpCode mmop,
'                                            TMS event)
Private Sub finishbinexpval(ByVal fs As Long, ByVal e1 As Long, ByVal e2 As Long, _
                            ByVal op As Long, ByVal v2 As Long, ByVal flip As Long, _
                            ByVal line As Long, ByVal mmop As Long, ByVal tmEvent As Long)
    Dim v1 As Long
    Dim pc As Long
    v1 = luaK_exp2anyreg(fs, e1)
    pc = luaK_codeABCk(fs, op, 0, v1, v2, 0)
    freeexps fs, e1, e2
    MemPutLong e1 + EXP_U_INFO, pc
    MemPutLong e1 + EXP_K, VRELOC
    luaK_fixline fs, line
    luaK_codeABCk fs, mmop, v1, v2, tmEvent, flip   ' to call metamethod
    luaK_fixline fs, line
End Sub

' lcode.c:1425  static void codebinexpval (FuncState *fs, BinOpr opr,
'                                         expdesc *e1, expdesc *e2, int line)
Private Sub codebinexpval(ByVal fs As Long, ByVal opr As Long, ByVal e1 As Long, _
                          ByVal e2 As Long, ByVal line As Long)
    Dim op As Long
    Dim v2 As Long
    op = binopr2op(opr, OPR_ADD, OP_ADD)
    v2 = luaK_exp2anyreg(fs, e2)                 ' make sure 'e2' is in a register
    finishbinexpval fs, e1, e2, op, v2, 0, line, OP_MMBIN, binopr2TM(opr)
End Sub

' lcode.c:1440  static void codebini (FuncState *fs, OpCode op, expdesc *e1,
'                                       expdesc *e2, int flip, int line,
'                                       TMS event)
Private Sub codebini(ByVal fs As Long, ByVal op As Long, ByVal e1 As Long, _
                     ByVal e2 As Long, ByVal flip As Long, ByVal line As Long, _
                     ByVal tmEvent As Long)
    Dim v2 As Long
    v2 = int2sC(I64Lo(expI64(e2)))               ' immediate operand
    finishbinexpval fs, e1, e2, op, v2, flip, line, OP_MMBINI, tmEvent
End Sub

' lcode.c:1452  static void codebinK (FuncState *fs, BinOpr opr, expdesc *e1,
'                                        expdesc *e2, int flip, int line)
Private Sub codebinK(ByVal fs As Long, ByVal opr As Long, ByVal e1 As Long, _
                     ByVal e2 As Long, ByVal flip As Long, ByVal line As Long)
    Dim tmEvent As Long
    Dim v2 As Long
    Dim op As Long
    tmEvent = binopr2TM(opr)
    v2 = MemGetLong(e2 + EXP_U_INFO)             ' K index
    op = binopr2op(opr, OPR_ADD, OP_ADDK)
    finishbinexpval fs, e1, e2, op, v2, flip, line, OP_MMBINK, tmEvent
End Sub

' lcode.c:1464  static int finishbinexpneg (FuncState *fs, expdesc *e1,
'                                          expdesc *e2, OpCode op, int line,
'                                          TMS event)
Private Function finishbinexpneg(ByVal fs As Long, ByVal e1 As Long, ByVal e2 As Long, _
                                 ByVal op As Long, ByVal line As Long, _
                                 ByVal tmEvent As Long) As Boolean
    Dim i2 As Currency
    Dim ni2 As Currency
    Dim lp As Long
    Dim ins As Long

    If Not isKint(e2) Then Exit Function         ' not an integer constant
    i2 = expI64(e2)
    ni2 = I64Neg(i2)
    If Not (fitsC64(i2) And fitsC64(ni2)) Then Exit Function
    finishbinexpval fs, e1, e2, op, int2sC(I64Lo(ni2)), 0, line, OP_MMBINI, tmEvent
    ' correct metamethod argument
    lp = MemGetLong(fsProto(fs) + P_CODE) + (MemGetLong(fs + FS_PC) - 1) * 4
    ins = MemGetLong(lp)
    SETARG_B ins, int2sC(I64Lo(i2))
    MemPutLong lp, ins
    finishbinexpneg = True
End Function

' lcode.c:1483  static void swapexps (expdesc *e1, expdesc *e2)
Private Sub swapexps(ByVal e1 As Long, ByVal e2 As Long)
    Dim tmp(0 To EXP_SIZE - 1) As Byte
    MemCopy VarPtr(tmp(0)), e1, EXP_SIZE
    MemCopy e1, e2, EXP_SIZE
    MemCopy e2, VarPtr(tmp(0)), EXP_SIZE
End Sub

' lcode.c:1491  static void codebinNoK (FuncState *fs, BinOpr opr,
'                                         expdesc *e1, expdesc *e2, int flip,
'                                         int line)
Private Sub codebinNoK(ByVal fs As Long, ByVal opr As Long, ByVal e1 As Long, _
                       ByVal e2 As Long, ByVal flip As Long, ByVal line As Long)
    If flip <> 0 Then swapexps e1, e2            ' back to original order
    codebinexpval fs, opr, e1, e2, line
End Sub

' lcode.c:1503  static void codearith (FuncState *fs, BinOpr opr,
'                                        expdesc *e1, expdesc *e2, int flip,
'                                        int line)
Private Sub codearith(ByVal fs As Long, ByVal opr As Long, ByVal e1 As Long, _
                      ByVal e2 As Long, ByVal flip As Long, ByVal line As Long)
    ' C: if (tonumeral(e2, NULL) && luaK_exp2K(fs, e2)) ...
    ' VB6 evaluates 'And' operands without a guaranteed left-to-right order,
    ' and luaK_exp2K mutates e2, so keep the two steps sequential.
    Dim isNum As Boolean
    isNum = tonumeral(e2, 0)
    If isNum Then
        If luaK_exp2K(fs, e2) Then
            codebinK fs, opr, e1, e2, flip, line     ' K operand
            Exit Sub
        End If
    End If
    codebinNoK fs, opr, e1, e2, flip, line
End Sub

' lcode.c:1517  static void codecommutative (FuncState *fs, BinOpr op,
'                                             expdesc *e1, expdesc *e2, int line)
Private Sub codecommutative(ByVal fs As Long, ByVal op As Long, ByVal e1 As Long, _
                            ByVal e2 As Long, ByVal line As Long)
    Dim flip As Long
    flip = 0
    If tonumeral(e1, 0) Then                     ' first operand numeric constant?
        swapexps e1, e2
        flip = 1
    End If
    If op = OPR_ADD And isSCint(e2) Then         ' immediate operand?
        codebini fs, OP_ADDI, e1, e2, flip, line, TM_ADD
    Else
        codearith fs, op, e1, e2, flip, line
    End If
End Sub

' lcode.c:1535  static void codebitwise (FuncState *fs, BinOpr opr,
'                                          expdesc *e1, expdesc *e2, int line)
Private Sub codebitwise(ByVal fs As Long, ByVal opr As Long, ByVal e1 As Long, _
                        ByVal e2 As Long, ByVal line As Long)
    Dim flip As Long
    flip = 0
    If MemGetLong(e1 + EXP_K) = VKINT Then
        swapexps e1, e2                          ' 'e2' will be constant operand
        flip = 1
    End If
    ' C: if (e2->k == VKINT && luaK_exp2K(fs, e2)) ...
    ' Split the test because luaK_exp2K mutates e2 (see codearith).
    Dim isK As Boolean
    If MemGetLong(e2 + EXP_K) = VKINT Then isK = luaK_exp2K(fs, e2)
    If isK Then
        codebinK fs, opr, e1, e2, flip, line
    Else
        codebinNoK fs, opr, e1, e2, flip, line
    End If
End Sub

' lcode.c:1553  static void codeorder (FuncState *fs, BinOpr opr,
'                                        expdesc *e1, expdesc *e2)
Private Sub codeorder(ByVal fs As Long, ByVal opr As Long, ByVal e1 As Long, _
                      ByVal e2 As Long)
    Dim r1 As Long
    Dim r2 As Long
    Dim im As Long
    Dim isfloat As Long
    Dim op As Long

    isfloat = 0
    If isSCnumber(e2, im, isfloat) Then
        r1 = luaK_exp2anyreg(fs, e1)             ' use immediate operand
        r2 = im
        op = binopr2op(opr, OPR_LT, OP_LTI)
    ElseIf isSCnumber(e1, im, isfloat) Then
        ' transform (A < B) to (B > A) and (A <= B) to (B >= A)
        r1 = luaK_exp2anyreg(fs, e2)
        r2 = im
        op = binopr2op(opr, OPR_LT, OP_GTI)
    Else                                         ' compare two registers
        r1 = luaK_exp2anyreg(fs, e1)
        r2 = luaK_exp2anyreg(fs, e2)
        op = binopr2op(opr, OPR_LT, OP_LT)
    End If
    freeexps fs, e1, e2
    MemPutLong e1 + EXP_U_INFO, condjump(fs, op, r1, r2, isfloat, 1)
    MemPutLong e1 + EXP_K, VJMP
End Sub

' lcode.c:1585  static void codeeq (FuncState *fs, BinOpr opr,
'                                     expdesc *e1, expdesc *e2)
Private Sub codeeq(ByVal fs As Long, ByVal opr As Long, ByVal e1 As Long, _
                   ByVal e2 As Long)
    Dim r1 As Long
    Dim r2 As Long
    Dim im As Long
    Dim isfloat As Long
    Dim op As Long
    Dim k As Long

    isfloat = 0
    If MemGetLong(e1 + EXP_K) <> VNONRELOC Then
        swapexps e1, e2
    End If
    r1 = luaK_exp2anyreg(fs, e1)                 ' 1st expression in register
    If isSCnumber(e2, im, isfloat) Then
        op = OP_EQI
        r2 = im                                  ' immediate operand
    ElseIf exp2RK(fs, e2) Then                   ' 2nd expression constant?
        op = OP_EQK
        r2 = MemGetLong(e2 + EXP_U_INFO)         ' constant index
    Else
        op = OP_EQ                               ' compare two registers
        r2 = luaK_exp2anyreg(fs, e2)
    End If
    freeexps fs, e1, e2
    If opr = OPR_EQ Then k = 1 Else k = 0
    MemPutLong e1 + EXP_U_INFO, condjump(fs, op, r1, r2, isfloat, k)
    MemPutLong e1 + EXP_K, VJMP
End Sub

' lcode.c:1616  void luaK_prefix (FuncState *fs, UnOpr opr, expdesc *e, int line)
Public Sub luaK_prefix(ByVal fs As Long, ByVal opr As Long, ByVal e As Long, _
                       ByVal line As Long)
    Dim ef(0 To EXP_SIZE - 1) As Byte
    Dim op As Long

    MemPutLong VarPtr(ef(0)) + EXP_K, VKINT
    putExpI64 VarPtr(ef(0)), I64Zero()
    MemPutLong VarPtr(ef(0)) + EXP_T, NO_JUMP
    MemPutLong VarPtr(ef(0)) + EXP_F, NO_JUMP

    luaK_dischargevars fs, e
    Select Case opr
        Case OPR_MINUS, OPR_BNOT                    ' use 'ef' as fake 2nd operand
            If Not constfolding(fs, opr + LUA_OPUNM, e, VarPtr(ef(0))) Then
                codeunexpval fs, unopr2op(opr), e, line
            End If
        Case OPR_LEN
            codeunexpval fs, unopr2op(opr), e, line
        Case OPR_NOT
            codenot fs, e
    End Select
End Sub

' lcode.c:1637  void luaK_infix (FuncState *fs, BinOpr op, expdesc *v)
Public Sub luaK_infix(ByVal fs As Long, ByVal op As Long, ByVal v As Long)
    Dim dummy As Long
    Dim dummy2 As Long
    luaK_dischargevars fs, v
    Select Case op
        Case OPR_AND
            luaK_goiftrue fs, v                  ' go ahead only if 'v' is true
        Case OPR_OR
            luaK_goiffalse fs, v                 ' go ahead only if false
        Case OPR_CONCAT
            luaK_exp2nextreg fs, v               ' operand must be on the stack
        Case OPR_ADD, OPR_SUB, OPR_MUL, OPR_DIV, OPR_IDIV, OPR_MOD, OPR_POW, _
             OPR_BAND, OPR_BOR, OPR_BXOR, OPR_SHL, OPR_SHR
            If Not tonumeral(v, 0) Then          ' keep numeral for folding
                luaK_exp2anyreg fs, v
            End If
        Case OPR_EQ, OPR_NE
            If Not tonumeral(v, 0) Then
                exp2RK fs, v
            End If
        Case OPR_LT, OPR_LE, OPR_GT, OPR_GE
            If Not isSCnumber(v, dummy, dummy2) Then
                luaK_exp2anyreg fs, v
            End If
    End Select
End Sub

' lcode.c:1686  static void codeconcat (FuncState *fs, expdesc *e1,
'                                        expdesc *e2, int line)
Private Sub codeconcat(ByVal fs As Long, ByVal e1 As Long, ByVal e2 As Long, _
                       ByVal line As Long)
    Dim ie2 As Long
    Dim ins As Long
    Dim n As Long

    ie2 = previousinstruction(fs)
    ins = MemGetLong(ie2)
    If GET_OPCODE(ins) = OP_CONCAT Then          ' is 'e2' a concatenation?
        n = GETARG_B(ins)                        ' # elements concatenated
        freeexp fs, e2
        SETARG_A ins, MemGetLong(e1 + EXP_U_INFO)  ' correct first element
        SETARG_B ins, n + 1                      ' concatenate one more
        MemPutLong ie2, ins
    Else
        luaK_codeABCk fs, OP_CONCAT, MemGetLong(e1 + EXP_U_INFO), 2, 0, 0
        freeexp fs, e2
        luaK_fixline fs, line
    End If
End Sub

' lcode.c:1706  void luaK_posfix (FuncState *fs, BinOpr opr, expdesc *e1,
'                                  expdesc *e2, int line)
Public Sub luaK_posfix(ByVal fs As Long, ByVal opr As Long, ByVal e1 As Long, _
                       ByVal e2 As Long, ByVal line As Long)
    Dim iv As Long

    luaK_dischargevars fs, e2
    If opr <= OPR_SHR Then                       ' foldbinop
        If constfolding(fs, opr + LUA_OPADD, e1, e2) Then Exit Sub
    End If
    Select Case opr
        Case OPR_AND
            iv = MemGetLong(e2 + EXP_F)
            luaK_concat fs, iv, MemGetLong(e1 + EXP_F)
            MemPutLong e2 + EXP_F, iv
            MemCopy e1, e2, EXP_SIZE             ' *e1 = *e2
        Case OPR_OR
            iv = MemGetLong(e2 + EXP_T)
            luaK_concat fs, iv, MemGetLong(e1 + EXP_T)
            MemPutLong e2 + EXP_T, iv
            MemCopy e1, e2, EXP_SIZE
        Case OPR_CONCAT
            luaK_exp2nextreg fs, e2
            codeconcat fs, e1, e2, line
        Case OPR_ADD, OPR_MUL
            codecommutative fs, opr, e1, e2, line
        Case OPR_SUB
            If Not finishbinexpneg(fs, e1, e2, OP_ADDI, line, TM_SUB) Then
                codearith fs, opr, e1, e2, 0, line
            End If
        Case OPR_DIV, OPR_IDIV, OPR_MOD, OPR_POW
            codearith fs, opr, e1, e2, 0, line
        Case OPR_BAND, OPR_BOR, OPR_BXOR
            codebitwise fs, opr, e1, e2, line
        Case OPR_SHL
            If isSCint(e1) Then
                swapexps e1, e2
                codebini fs, OP_SHLI, e1, e2, 1, line, TM_SHL
            ElseIf Not finishbinexpneg(fs, e1, e2, OP_SHRI, line, TM_SHL) Then
                codebinexpval fs, opr, e1, e2, line
            End If
        Case OPR_SHR
            If isSCint(e2) Then
                codebini fs, OP_SHRI, e1, e2, 0, line, TM_SHR
            Else
                codebinexpval fs, opr, e1, e2, line
            End If
        Case OPR_EQ, OPR_NE
            codeeq fs, opr, e1, e2
        Case OPR_GT, OPR_GE
            ' '(a > b)' <=> '(b < a)'; '(a >= b)' <=> '(b <= a)'
            swapexps e1, e2
            opr = (opr - OPR_GT) + OPR_LT
            codeorder fs, opr, e1, e2
        Case OPR_LT, OPR_LE
            codeorder fs, opr, e1, e2
    End Select
End Sub

' lcode.c:1787  void luaK_fixline (FuncState *fs, int line)
Public Sub luaK_fixline(ByVal fs As Long, ByVal line As Long)
    removelastlineinfo fs
    savelineinfo fs, fsProto(fs), line
End Sub

' lcode.c:1793  void luaK_settablesize (FuncState *fs, int pc, int ra,
'                                       int asize, int hsize)
Public Sub luaK_settablesize(ByVal fs As Long, ByVal pc As Long, ByVal ra As Long, _
                             ByVal asize As Long, ByVal hsize As Long)
    Dim inst As Long
    Dim rb As Long
    Dim extra As Long
    Dim rc As Long
    Dim k As Long

    inst = MemGetLong(fsProto(fs) + P_CODE) + pc * 4
    If hsize <> 0 Then
        rb = luaO_ceillog2(hsize) + 1            ' hash size
    Else
        rb = 0
    End If
    extra = asize \ (MAXARG_C + 1)               ' higher bits of array size
    rc = asize Mod (MAXARG_C + 1)                ' lower bits of array size
    If extra > 0 Then k = 1 Else k = 0
    MemPutLong inst, CREATE_ABCk(OP_NEWTABLE, ra, rb, rc, k)
    MemPutLong inst + 4, CREATE_Ax(OP_EXTRAARG, extra)
End Sub

' lcode.c:1811  void luaK_setlist (FuncState *fs, int base, int nelems, int tostore)
Public Sub luaK_setlist(ByVal fs As Long, ByVal base As Long, ByVal nelems As Long, _
                        ByVal tostore As Long)
    Dim extra As Long
    If tostore = LUA_MULTRET Then tostore = 0
    If nelems <= MAXARG_C Then
        luaK_codeABCk fs, OP_SETLIST, base, tostore, nelems, 0
    Else
        extra = nelems \ (MAXARG_C + 1)
        nelems = nelems Mod (MAXARG_C + 1)
        luaK_codeABCk fs, OP_SETLIST, base, tostore, nelems, 1
        codeextraarg fs, extra
    End If
    MemPutByte fs + FS_FREEREG, base + 1         ' free list-value registers
End Sub

' lcode.c:1830  static int finaltarget (Instruction *code, int i)
Private Function finaltarget(ByVal code As Long, ByVal i As Long) As Long
    Dim count As Long
    Dim pc As Long
    For count = 0 To 99                          ' avoid infinite loops
        pc = MemGetLong(code + i * 4)
        If GET_OPCODE(pc) <> OP_JMP Then Exit For
        i = i + GETARG_sJ(pc) + 1
    Next count
    finaltarget = i
End Function

' lcode.c:1847  void luaK_finish (FuncState *fs)
Public Sub luaK_finish(ByVal fs As Long)
    Dim i As Long
    Dim p As Long
    Dim pc As Long
    Dim ins As Long
    Dim target As Long

    p = fsProto(fs)
    For i = 0 To MemGetLong(fs + FS_PC) - 1
        pc = MemGetLong(p + P_CODE) + i * 4
        ins = MemGetLong(pc)
        Select Case GET_OPCODE(ins)
            Case OP_RETURN0, OP_RETURN1
                If MemGetByte(fs + FS_NEEDCLOSE) <> 0 Or _
                   MemGetByte(p + P_IS_VARARG) <> 0 Then
                    ' use OP_RETURN to do the extra work
                    SET_OPCODE ins, OP_RETURN
                    MemPutLong pc, ins
                    If MemGetByte(fs + FS_NEEDCLOSE) <> 0 Then
                        SETARG_k ins, 1
                    End If
                    If MemGetByte(p + P_IS_VARARG) <> 0 Then
                        SETARG_C ins, MemGetByte(p + P_NUMPARAMS) + 1
                    End If
                    MemPutLong pc, ins
                End If
            Case OP_RETURN, OP_TAILCALL
                If MemGetByte(fs + FS_NEEDCLOSE) <> 0 Then
                    SETARG_k ins, 1                  ' needs to close
                End If
                If MemGetByte(p + P_IS_VARARG) <> 0 Then
                    SETARG_C ins, MemGetByte(p + P_NUMPARAMS) + 1
                End If
                MemPutLong pc, ins
            Case OP_JMP
                target = finaltarget(MemGetLong(p + P_CODE), i)
                fixjump fs, i, target
            End Select
    Next i
End Sub
