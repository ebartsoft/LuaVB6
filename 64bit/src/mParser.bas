Attribute VB_Name = "mParser"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\lparser.c (1966 lines)
' Header : lparser.h
' Role   : Recursive-descent parser (Lua source -> bytecode via mCode)
' Status : COMPLETE (full grammar; verified by TestParser/TestExec)
'
' Do not rename this module: the translation ledger and the porting guide
' reference it by this name. Keep the C function names (VB6 is case-insensitive).
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'===============================================================================
Option Explicit

' maximum number of local variables per function
Public Const MAXVARS As Long = 200

' kinds of variables
Public Const VDKREG As Long = 0
Public Const RDKCONST As Long = 1
Public Const RDKTOCLOSE As Long = 2
Public Const RDKCTC As Long = 3

' local layouts not in mLayout (parser-private structures)
Private Const CC_V As Long = 0
Private Const CC_T As Long = 24
Private Const CC_NH As Long = 28
Private Const CC_NA As Long = 32
Private Const CC_TOSTORE As Long = 36
Private Const CC_SIZE As Long = 40

Private Const LHS_PREV As Long = 0
Private Const LHS_V As Long = 4
Private Const LHS_SIZE As Long = 28

Private Const UNARY_PRIORITY As Long = 12
Private Const SHRT_MAX As Long = 32767

' stable pointers for luaM_growvector's 'what' argument
Private mPwLocalVars As Long
Private mPwUpvalues As Long
Private mPwLabels As Long
Private mPwFunctions As Long

'--- small helpers --------------------------------------------------------------

Private Function fsLs(ByVal fs As Long) As Long
    fsLs = MemGetLong(fs + FS_LS)
End Function

Private Function fsL(ByVal fs As Long) As Long
    fsL = MemGetLong(fsLs(fs) + LEX_L)
End Function

Private Function fsF(ByVal fs As Long) As Long
    fsF = MemGetLong(fs + FS_F)
End Function

Private Function dydOf(ByVal ls As Long) As Long
    dydOf = MemGetLong(ls + LEX_DYD)
End Function

Private Function lexL(ByVal ls As Long) As Long
    lexL = MemGetLong(ls + LEX_L)
End Function

Private Function lexFS(ByVal ls As Long) As Long
    lexFS = MemGetLong(ls + LEX_FS)
End Function

Private Function instrPtr(ByVal fs As Long, ByVal e As Long) As Long
    instrPtr = MemGetLong(fsF(fs) + P_CODE) + MemGetLong(e + EXP_U_INFO) * 4
End Function

' getlocalvardesc (FuncState *fs, int vidx)
Private Function getlocalvardesc(ByVal fs As Long, ByVal vidx As Long) As Long
    Dim dyd As Long
    dyd = dydOf(fsLs(fs))
    getlocalvardesc = MemGetLong(dyd + DD_ACTVAR_ARR) + _
                      (MemGetLong(fs + FS_FIRSTLOCAL) + vidx) * VD_SIZE
End Function

' reglevel (FuncState *fs, int nvar)
Private Function reglevel(ByVal fs As Long, ByVal nvar As Long) As Long
    Dim vd As Long
    Do While nvar > 0
        nvar = nvar - 1
        vd = getlocalvardesc(fs, nvar)
        If MemGetByte(vd + VD_KIND) <> RDKCTC Then
            reglevel = MemGetByte(vd + VD_RIDX) + 1
            Exit Function
        End If
    Loop
    reglevel = 0
End Function

Private Function hasmultret(ByVal k As Long) As Boolean
    hasmultret = (k = VCALL Or k = VVARARG)
End Function

Private Function vkisvar(ByVal k As Long) As Boolean
    vkisvar = (k >= VLOCAL And k <= VINDEXSTR)
End Function

Private Function vkisindexed(ByVal k As Long) As Boolean
    vkisindexed = (k >= VINDEXED And k <= VINDEXSTR)
End Function

Private Function whatLocalVars() As Long
    If mPwLocalVars = 0 Then mPwLocalVars = AllocCStringA("local variables")
    whatLocalVars = mPwLocalVars
End Function

Private Function whatUpvalues() As Long
    If mPwUpvalues = 0 Then mPwUpvalues = AllocCStringA("upvalues")
    whatUpvalues = mPwUpvalues
End Function

Private Function whatLabels() As Long
    If mPwLabels = 0 Then mPwLabels = AllocCStringA("labels/gotos")
    whatLabels = mPwLabels
End Function

Private Function whatFunctions() As Long
    If mPwFunctions = 0 Then mPwFunctions = AllocCStringA("functions")
    whatFunctions = mPwFunctions
End Function

' grow a vector through a ByRef size variable
Private Function growVec(ByVal L As Long, ByVal block As Long, ByVal nelems As Long, _
                         ByRef psize As Long, ByVal elemSize As Long, _
                         ByVal limit As Long, ByVal what As Long) As Long
    growVec = luaM_growvector(L, block, nelems, VarPtr(psize), elemSize, limit, what)
End Function

' luaK_jumpto(fs,t) = luaK_patchlist(fs, luaK_jump(fs), t)
Private Sub luaK_jumpto(ByVal fs As Long, ByVal t As Long)
    luaK_patchlist fs, luaK_jump(fs), t
End Sub

' #define enterlevel(ls) luaE_incCstack(ls->L)
Private Sub enterlevel(ByVal ls As Long)
    luaE_incCstack lexL(ls)
End Sub

' #define leavelevel(ls) ((ls)->L->nCcalls--)
Private Sub leavelevel(ByVal ls As Long)
    Dim L As Long
    L = lexL(ls)
    MemPutLong L + LS_NCCALLS, MemGetLong(L + LS_NCCALLS) - 1
End Sub

' luaK_setmultret(fs,e) = luaK_setreturns(fs, e, LUA_MULTRET)
Private Sub luaK_setmultret(ByVal fs As Long, ByVal e As Long)
    luaK_setreturns fs, e, LUA_MULTRET
End Sub

Private Function prioLeft(ByVal op As Long) As Long
    Select Case op
        Case OPR_ADD, OPR_SUB
            prioLeft = 10
        Case OPR_MUL, OPR_MOD
            prioLeft = 11
        Case OPR_POW
            prioLeft = 14
        Case OPR_DIV, OPR_IDIV
            prioLeft = 11
        Case OPR_BAND
            prioLeft = 6
        Case OPR_BOR
            prioLeft = 4
        Case OPR_BXOR
            prioLeft = 5
        Case OPR_SHL, OPR_SHR
            prioLeft = 7
        Case OPR_CONCAT
            prioLeft = 9
        Case OPR_EQ, OPR_LT, OPR_LE, OPR_NE, OPR_GT, OPR_GE
            prioLeft = 3
        Case OPR_AND
            prioLeft = 2
        Case OPR_OR
            prioLeft = 1
        Case Else
            prioLeft = 0
    End Select
End Function

Private Function prioRight(ByVal op As Long) As Long
    Select Case op
        Case OPR_POW
            prioRight = 13
        Case OPR_CONCAT
            prioRight = 8
        Case Else
            prioRight = prioLeft(op)
    End Select
End Function

'===============================================================================
' grammar helpers
'===============================================================================

' lparser.c:68  static l_noret error_expected (LexState *ls, int token)
Private Sub error_expected(ByVal ls As Long, ByVal token As Long)
    Dim L As Long
    L = lexL(ls)
    luaX_syntaxerror ls, CStringA(luaO_pushfstring1(L, "%s expected", _
                                 CStringA(luaX_token2str(ls, token))))
End Sub

' lparser.c:74  static l_noret errorlimit (FuncState *fs, int limit,
'                                           const char *what)
Private Sub errorlimit(ByVal fs As Long, ByVal limit As Long, ByVal what As String)
    Dim L As Long
    Dim ln As Long
    Dim where As String
    Dim msg As String
    L = fsL(fs)
    ln = MemGetLong(fsF(fs) + P_LINEDEFINED)
    If ln = 0 Then
        where = "main function"
    Else
        where = CStringA(luaO_pushfstring1(L, "function at line %d", ln))
    End If
    msg = CStringA(luaO_pushfstring3(L, "too many %s (limit is %d) in %s", _
                                     what, limit, where))
    luaX_syntaxerror fsLs(fs), msg
End Sub

' lparser.c:87  static void checklimit (FuncState *fs, int v, int l,
'                                        const char *what)
Private Sub checklimit(ByVal fs As Long, ByVal v As Long, ByVal l As Long, _
                       ByVal what As String)
    If v > l Then errorlimit fs, l, what
End Sub

' lparser.c:95  static int testnext (LexState *ls, int c)
Private Function testnext(ByVal ls As Long, ByVal c As Long) As Boolean
    If MemGetLong(ls + LEX_T) = c Then
        luaX_next ls
        testnext = True
    End If
End Function

' lparser.c:107  static void check (LexState *ls, int c)
Private Sub checkTok(ByVal ls As Long, ByVal c As Long)
    If MemGetLong(ls + LEX_T) <> c Then error_expected ls, c
End Sub

' lparser.c:116  static void checknext (LexState *ls, int c)
Private Sub checknext(ByVal ls As Long, ByVal c As Long)
    checkTok ls, c
    luaX_next ls
End Sub

' #define check_condition(ls,c,msg)
Private Sub check_condition(ByVal ls As Long, ByVal c As Boolean, ByVal msg As String)
    If Not c Then luaX_syntaxerror ls, msg
End Sub

' lparser.c:130  static void check_match (LexState *ls, int what, int who, int where)
Private Sub check_match(ByVal ls As Long, ByVal what As Long, ByVal who As Long, _
                        ByVal where As Long)
    If Not testnext(ls, what) Then
        If where = MemGetLong(ls + LEX_LINENUMBER) Then
            error_expected ls, what
        Else
            luaX_syntaxerror ls, CStringA(luaO_pushfstring3(lexL(ls), _
                "%s expected (to close %s at line %d)", _
                CStringA(luaX_token2str(ls, what)), _
                CStringA(luaX_token2str(ls, who)), where))
        End If
    End If
End Sub

' lparser.c:143  static TString *str_checkname (LexState *ls)
Private Function str_checkname(ByVal ls As Long) As Long
    checkTok ls, TK_NAME
    str_checkname = MemGetLong(ls + LEX_T + 8)
    luaX_next ls
End Function

' lparser.c:152  static void init_exp (expdesc *e, expkind k, int i)
Private Sub init_exp(ByVal e As Long, ByVal k As Long, ByVal i As Long)
    MemPutLong e + EXP_F, NO_JUMP
    MemPutLong e + EXP_T, NO_JUMP
    MemPutLong e + EXP_K, k
    MemPutLong e + EXP_U_INFO, i
End Sub

' lparser.c:159  static void codestring (expdesc *e, TString *s)
Private Sub codestring(ByVal e As Long, ByVal s As Long)
    MemPutLong e + EXP_F, NO_JUMP
    MemPutLong e + EXP_T, NO_JUMP
    MemPutLong e + EXP_K, VKSTR
    MemPutLong e + EXP_U_STRVAL, s
End Sub

' lparser.c:166  static void codename (LexState *ls, expdesc *e)
Private Sub codename(ByVal ls As Long, ByVal e As Long)
    codestring e, str_checkname(ls)
End Sub

' lparser.c:175  static int registerlocalvar (LexState *ls, FuncState *fs,
'                                              TString *varname)
Private Function registerlocalvar(ByVal ls As Long, ByVal fs As Long, _
                                  ByVal varname As Long) As Long
    Dim f As Long
    Dim L As Long
    Dim oldsize As Long
    Dim ndv As Long
    Dim sz As Long
    Dim lv As Long

    f = fsF(fs)
    L = lexL(ls)
    oldsize = MemGetLong(f + P_SIZELOCVARS)
    ndv = MemGetShort(fs + FS_NDEBUGVARS)
    sz = oldsize
    MemPutLong f + P_LOCVARS, growVec(L, MemGetLong(f + P_LOCVARS), ndv, sz, _
                    LV_SIZE, SHRT_MAX, whatLocalVars())
    MemPutLong f + P_SIZELOCVARS, sz
    Do While oldsize < MemGetLong(f + P_SIZELOCVARS)
        MemPutLong MemGetLong(f + P_LOCVARS) + oldsize * LV_SIZE + LV_VARNAME, 0
        oldsize = oldsize + 1
    Loop
    lv = MemGetLong(f + P_LOCVARS) + ndv * LV_SIZE
    MemPutLong lv + LV_VARNAME, varname
    MemPutLong lv + LV_STARTPC, MemGetLong(fs + FS_PC)
    registerlocalvar = ndv
    MemPutShort fs + FS_NDEBUGVARS, ndv + 1
End Function

' lparser.c:193  static int new_localvar (LexState *ls, TString *name)
Private Function new_localvar(ByVal ls As Long, ByVal name As Long) As Long
    Dim L As Long
    Dim fs As Long
    Dim dyd As Long
    Dim n As Long
    Dim sz As Long
    Dim var As Long

    L = lexL(ls)
    fs = lexFS(ls)
    dyd = dydOf(ls)
    n = MemGetLong(dyd + DD_ACTVAR_N)
    checklimit fs, n + 1 - MemGetLong(fs + FS_FIRSTLOCAL), MAXVARS, _
               "local variables"
    sz = MemGetLong(dyd + DD_ACTVAR_SIZE)
    MemPutLong dyd + DD_ACTVAR_ARR, growVec(L, MemGetLong(dyd + DD_ACTVAR_ARR), _
                    n + 1, sz, VD_SIZE, SHRT_MAX, whatLocalVars())
    MemPutLong dyd + DD_ACTVAR_SIZE, sz
    var = MemGetLong(dyd + DD_ACTVAR_ARR) + n * VD_SIZE
    MemPutLong dyd + DD_ACTVAR_N, n + 1
    MemPutByte var + VD_KIND, VDKREG
    MemPutLong var + VD_NAME, name
    new_localvar = n - MemGetLong(fs + FS_FIRSTLOCAL)
End Function

' #define new_localvarliteral(ls,v)
Private Function new_localvarliteral(ByVal ls As Long, ByVal v As String) As Long
    new_localvarliteral = new_localvar(ls, luaX_newstring(ls, _
        AllocCStringA(v), Len(v)))
End Function

' lparser.c:251  static LocVar *localdebuginfo (FuncState *fs, int vidx)
Private Function localdebuginfo(ByVal fs As Long, ByVal vidx As Long) As Long
    Dim vd As Long
    Dim idx As Long
    vd = getlocalvardesc(fs, vidx)
    If MemGetByte(vd + VD_KIND) = RDKCTC Then Exit Function
    idx = MemGetShort(vd + VD_PIDX)
    localdebuginfo = MemGetLong(fsF(fs) + P_LOCVARS) + idx * LV_SIZE
End Function

' lparser.c:266  static void init_var (FuncState *fs, expdesc *e, int vidx)
Private Sub init_var(ByVal fs As Long, ByVal e As Long, ByVal vidx As Long)
    MemPutLong e + EXP_F, NO_JUMP
    MemPutLong e + EXP_T, NO_JUMP
    MemPutLong e + EXP_K, VLOCAL
    MemPutShort e + EXP_U_VAR_VIDX, vidx
    MemPutByte e + EXP_U_VAR_RIDX, MemGetByte(getlocalvardesc(fs, vidx) + VD_RIDX)
End Sub

' lparser.c:277  static void check_readonly (LexState *ls, expdesc *e)
Private Sub check_readonly(ByVal ls As Long, ByVal e As Long)
    Dim fs As Long
    Dim varname As Long
    Dim vd As Long
    Dim up As Long

    fs = lexFS(ls)
    varname = 0
    Select Case MemGetLong(e + EXP_K)
        Case VCONST
            varname = MemGetLong(MemGetLong(dydOf(ls) + DD_ACTVAR_ARR) + _
                      MemGetLong(e + EXP_U_INFO) * VD_SIZE + VD_NAME)
        Case VLOCAL
            vd = getlocalvardesc(fs, MemGetShort(e + EXP_U_VAR_VIDX))
            If MemGetByte(vd + VD_KIND) <> VDKREG Then
                varname = MemGetLong(vd + VD_NAME)
            End If
        Case VUPVAL
            up = MemGetLong(fsF(fs) + P_UPVALUES) + _
                 MemGetLong(e + EXP_U_INFO) * UVD_SIZE
            If MemGetByte(up + UVD_KIND) <> VDKREG Then
                varname = MemGetLong(up + UVD_NAME)
            End If
        Case Else
            Exit Sub
    End Select
    If varname <> 0 Then
        luaK_semerror ls, CStringA(luaO_pushfstring1(lexL(ls), _
            "attempt to assign to const variable '%s'", CStringA(getstr(varname))))
    End If
End Sub

' lparser.c:311  static void adjustlocalvars (LexState *ls, int nvars)
Private Sub adjustlocalvars(ByVal ls As Long, ByVal nvars As Long)
    Dim fs As Long
    Dim rl As Long
    Dim i As Long
    Dim vidx As Long
    Dim var As Long
    fs = lexFS(ls)
    rl = luaY_nvarstack(fs)
    For i = 0 To nvars - 1
        vidx = MemGetByte(fs + FS_NACTVAR)
        MemPutByte fs + FS_NACTVAR, vidx + 1
        var = getlocalvardesc(fs, vidx)
        MemPutByte var + VD_RIDX, rl And &HFF
        rl = rl + 1
        MemPutShort var + VD_PIDX, registerlocalvar(ls, fs, MemGetLong(var + VD_NAME))
    Next i
End Sub

' lparser.c:328  static void removevars (FuncState *fs, int tolevel)
Private Sub removevars(ByVal fs As Long, ByVal tolevel As Long)
    Dim dyd As Long
    Dim var As Long
    Dim nact As Long
    dyd = dydOf(fsLs(fs))
    nact = MemGetByte(fs + FS_NACTVAR)
    MemPutLong dyd + DD_ACTVAR_N, MemGetLong(dyd + DD_ACTVAR_N) - (nact - tolevel)
    Do While MemGetByte(fs + FS_NACTVAR) > tolevel
        nact = MemGetByte(fs + FS_NACTVAR) - 1
        MemPutByte fs + FS_NACTVAR, nact
        var = localdebuginfo(fs, nact)
        If var <> 0 Then MemPutLong var + LV_ENDPC, MemGetLong(fs + FS_PC)
    Loop
End Sub

' lparser.c:342  static int searchupvalue (FuncState *fs, TString *name)
Private Function searchupvalue(ByVal fs As Long, ByVal name As Long) As Long
    Dim i As Long
    Dim up As Long
    Dim n As Long
    n = MemGetByte(fs + FS_NUPS)
    For i = 0 To n - 1
        up = MemGetLong(fsF(fs) + P_UPVALUES) + i * UVD_SIZE
        If MemGetLong(up + UVD_NAME) = name Then
            searchupvalue = i
            Exit Function
        End If
    Next i
    searchupvalue = -1
End Function

' lparser.c:352  static Upvaldesc *allocupvalue (FuncState *fs)
Private Function allocupvalue(ByVal fs As Long) As Long
    Dim f As Long
    Dim oldsize As Long
    Dim sz As Long
    Dim nups As Long
    Dim p As Long
    f = fsF(fs)
    oldsize = MemGetLong(f + P_SIZEUPVALUES)
    nups = MemGetByte(fs + FS_NUPS)
    checklimit fs, nups + 1, MAXUPVAL, "upvalues"
    sz = oldsize
    MemPutLong f + P_UPVALUES, growVec(fsL(fs), MemGetLong(f + P_UPVALUES), nups, _
                    sz, UVD_SIZE, MAXUPVAL, whatUpvalues())
    MemPutLong f + P_SIZEUPVALUES, sz
    Do While oldsize < MemGetLong(f + P_SIZEUPVALUES)
        MemPutLong MemGetLong(f + P_UPVALUES) + oldsize * UVD_SIZE + UVD_NAME, 0
        oldsize = oldsize + 1
    Loop
    p = MemGetLong(f + P_UPVALUES) + nups * UVD_SIZE
    MemPutByte fs + FS_NUPS, nups + 1
    allocupvalue = p
End Function

' lparser.c:364  static int newupvalue (FuncState *fs, TString *name, expdesc *v)
Private Function newupvalue(ByVal fs As Long, ByVal name As Long, ByVal v As Long) As Long
    Dim up As Long
    Dim prev As Long
    Dim vd As Long
    up = allocupvalue(fs)
    prev = MemGetLong(fs + FS_PREV)
    If MemGetLong(v + EXP_K) = VLOCAL Then
        MemPutByte up + UVD_INSTACK, 1
        MemPutByte up + UVD_IDX, MemGetByte(v + EXP_U_VAR_RIDX)
        vd = getlocalvardesc(prev, MemGetShort(v + EXP_U_VAR_VIDX))
        MemPutByte up + UVD_KIND, MemGetByte(vd + VD_KIND)
    Else
        MemPutByte up + UVD_INSTACK, 0
        MemPutByte up + UVD_IDX, MemGetLong(v + EXP_U_INFO) And &HFF
        MemPutByte up + UVD_KIND, MemGetByte(MemGetLong(MemGetLong(prev + FS_F) + _
                      P_UPVALUES) + MemGetLong(v + EXP_U_INFO) * UVD_SIZE + UVD_KIND)
    End If
    MemPutLong up + UVD_NAME, name
    newupvalue = MemGetByte(fs + FS_NUPS) - 1
End Function

' lparser.c:390  static int searchvar (FuncState *fs, TString *n, expdesc *var)
Private Function searchvar(ByVal fs As Long, ByVal n As Long, ByVal var As Long) As Long
    Dim i As Long
    Dim vd As Long
    For i = MemGetByte(fs + FS_NACTVAR) - 1 To 0 Step -1
        vd = getlocalvardesc(fs, i)
        If MemGetLong(vd + VD_NAME) = n Then
            If MemGetByte(vd + VD_KIND) = RDKCTC Then
                init_exp var, VCONST, MemGetLong(fs + FS_FIRSTLOCAL) + i
            Else
                init_var fs, var, i
            End If
            searchvar = MemGetLong(var + EXP_K)
            Exit Function
        End If
    Next i
    searchvar = -1
End Function

' lparser.c:410  static void markupval (FuncState *fs, int level)
Private Sub markupval(ByVal fs As Long, ByVal level As Long)
    Dim bl As Long
    bl = MemGetLong(fs + FS_BL)
    Do While MemGetByte(bl + BL_NACTVAR) > level
        bl = MemGetLong(bl + BL_PREVIOUS)
    Loop
    MemPutByte bl + BL_UPVAL, 1
    MemPutByte fs + FS_NEEDCLOSE, 1
End Sub

' lparser.c:422  static void marktobeclosed (FuncState *fs)
Private Sub marktobeclosed(ByVal fs As Long)
    Dim bl As Long
    bl = MemGetLong(fs + FS_BL)
    MemPutByte bl + BL_UPVAL, 1
    MemPutByte bl + BL_INSIDETBC, 1
    MemPutByte fs + FS_NEEDCLOSE, 1
End Sub

' lparser.c:435  static void singlevaraux (FuncState *fs, TString *n,
'                                          expdesc *var, int base)
Private Sub singlevaraux(ByVal fs As Long, ByVal n As Long, ByVal var As Long, _
                         ByVal base As Long)
    Dim v As Long
    Dim idx As Long
    If fs = 0 Then
        init_exp var, VVOID, 0
        Exit Sub
    End If
    v = searchvar(fs, n, var)
    If v >= 0 Then
        If v = VLOCAL And base = 0 Then
            markupval fs, MemGetShort(var + EXP_U_VAR_VIDX)
        End If
    Else
        idx = searchupvalue(fs, n)
        If idx < 0 Then
            singlevaraux MemGetLong(fs + FS_PREV), n, var, 0
            If MemGetLong(var + EXP_K) = VLOCAL Or _
               MemGetLong(var + EXP_K) = VUPVAL Then
                idx = newupvalue(fs, n, var)
            Else
                Exit Sub
            End If
        End If
        init_exp var, VUPVAL, idx
    End If
End Sub

' lparser.c:463  static void singlevar (LexState *ls, expdesc *var)
Private Sub singlevar(ByVal ls As Long, ByVal var As Long)
    Dim varname As Long
    Dim fs As Long
    Dim key As Long
    varname = str_checkname(ls)
    fs = lexFS(ls)
    singlevaraux fs, varname, var, 1
    If MemGetLong(var + EXP_K) = VVOID Then
        key = MemAllocZero(EXP_SIZE)
        singlevaraux fs, MemGetLong(ls + LEX_ENVN), var, 1
        luaK_exp2anyregup fs, var
        codestring key, varname
        luaK_indexed fs, var, key
        MemFree key
    End If
End Sub

' lparser.c:482  static void adjust_assign (LexState *ls, int nvars, int nexps,
'                                          expdesc *e)
Private Sub adjust_assign(ByVal ls As Long, ByVal nvars As Long, ByVal nexps As Long, _
                          ByVal e As Long)
    Dim fs As Long
    Dim needed As Long
    Dim extra As Long
    Dim frg As Long
    fs = lexFS(ls)
    needed = nvars - nexps
    If hasmultret(MemGetLong(e + EXP_K)) Then
        extra = needed + 1
        If extra < 0 Then extra = 0
        luaK_setreturns fs, e, extra
    Else
        If MemGetLong(e + EXP_K) <> VVOID Then luaK_exp2nextreg fs, e
        If needed > 0 Then luaK_nil fs, MemGetByte(fs + FS_FREEREG), needed
    End If
    If needed > 0 Then
        luaK_reserveregs fs, needed
    Else
        frg = MemGetByte(fs + FS_FREEREG) + needed
        MemPutByte fs + FS_FREEREG, frg And &HFF
    End If
End Sub

'--- goto/label handling -------------------------------------------------------

' lparser.c:514  static l_noret jumpscopeerror (LexState *ls, Labeldesc *gt)
Private Sub jumpscopeerror(ByVal ls As Long, ByVal gt As Long)
    Dim varname As String
    Dim msg As String
    varname = CStringA(getstr(MemGetLong(getlocalvardesc(lexFS(ls), _
              MemGetByte(gt + LD_NACTVAR)) + VD_NAME)))
    msg = CStringA(luaO_pushfstring3(lexL(ls), _
          "<goto %s> at line %d jumps into the scope of local '%s'", _
          CStringA(getstr(MemGetLong(gt + LD_NAME))), MemGetLong(gt + LD_LINE), _
          varname))
    luaK_semerror ls, msg
End Sub

' lparser.c:527  static void solvegoto (LexState *ls, int g, Labeldesc *label)
Private Sub solvegoto(ByVal ls As Long, ByVal g As Long, ByVal label As Long)
    Dim gl As Long
    Dim gt As Long
    Dim i As Long
    Dim n As Long
    gl = dydOf(ls) + DD_GT
    gt = MemGetLong(gl + LL_ARR) + g * LD_SIZE
    If MemGetByte(gt + LD_NACTVAR) < MemGetByte(label + LD_NACTVAR) Then
        jumpscopeerror ls, gt
    End If
    luaK_patchlist lexFS(ls), MemGetLong(gt + LD_PC), MemGetLong(label + LD_PC)
    n = MemGetLong(gl + LL_N)
    For i = g To n - 2
        MemCopy MemGetLong(gl + LL_ARR) + i * LD_SIZE, _
                MemGetLong(gl + LL_ARR) + (i + 1) * LD_SIZE, LD_SIZE
    Next i
    MemPutLong gl + LL_N, n - 1
End Sub

' lparser.c:544  static Labeldesc *findlabel (LexState *ls, TString *name)
Private Function findlabel(ByVal ls As Long, ByVal name As Long) As Long
    Dim dyd As Long
    Dim i As Long
    Dim n As Long
    Dim lb As Long
    dyd = dydOf(ls)
    n = MemGetLong(dyd + DD_LABEL + LL_N)
    For i = MemGetLong(lexFS(ls) + FS_FIRSTLABEL) To n - 1
        lb = MemGetLong(dyd + DD_LABEL + LL_ARR) + i * LD_SIZE
        If MemGetLong(lb + LD_NAME) = name Then
            findlabel = lb
            Exit Function
        End If
    Next i
    findlabel = 0
End Function

' lparser.c:560  static int newlabelentry (LexState *ls, Labellist *l,
'                                          TString *name, int line, int pc)
Private Function newlabelentry(ByVal ls As Long, ByVal l As Long, ByVal name As Long, _
                               ByVal ln As Long, ByVal pc As Long) As Long
    Dim n As Long
    Dim sz As Long
    Dim e As Long
    n = MemGetLong(l + LL_N)
    sz = MemGetLong(l + LL_SIZE)
    MemPutLong l + LL_ARR, growVec(lexL(ls), MemGetLong(l + LL_ARR), n, sz, _
                    LD_SIZE, SHRT_MAX, whatLabels())
    MemPutLong l + LL_SIZE, sz
    e = MemGetLong(l + LL_ARR) + n * LD_SIZE
    MemPutLong e + LD_NAME, name
    MemPutLong e + LD_LINE, ln
    MemPutByte e + LD_NACTVAR, MemGetByte(lexFS(ls) + FS_NACTVAR)
    MemPutByte e + LD_CLOSE, 0
    MemPutLong e + LD_PC, pc
    MemPutLong l + LL_N, n + 1
    newlabelentry = n
End Function

' lparser.c:575  static int newgotoentry (LexState *ls, TString *name, int line, int pc)
Private Function newgotoentry(ByVal ls As Long, ByVal name As Long, ByVal ln As Long, _
                              ByVal pc As Long) As Long
    newgotoentry = newlabelentry(ls, dydOf(ls) + DD_GT, name, ln, pc)
End Function

' lparser.c:585  static int solvegotos (LexState *ls, Labeldesc *lb)
Private Function solvegotos(ByVal ls As Long, ByVal lb As Long) As Long
    Dim gl As Long
    Dim i As Long
    Dim n As Long
    Dim needsclose As Long
    Dim e As Long
    gl = dydOf(ls) + DD_GT
    needsclose = 0
    i = MemGetLong(MemGetLong(lexFS(ls) + FS_BL) + BL_FIRSTGOTO)
    Do While i < MemGetLong(gl + LL_N)
        e = MemGetLong(gl + LL_ARR) + i * LD_SIZE
        If MemGetLong(e + LD_NAME) = MemGetLong(lb + LD_NAME) Then
            needsclose = needsclose Or MemGetByte(e + LD_CLOSE)
            solvegoto ls, i, lb
        Else
            i = i + 1
        End If
    Loop
    solvegotos = needsclose
End Function

' lparser.c:608  static int createlabel (LexState *ls, TString *name, int line,
'                                          int last)
Private Function createlabel(ByVal ls As Long, ByVal name As Long, ByVal ln As Long, _
                             ByVal last As Long) As Long
    Dim fs As Long
    Dim ll As Long
    Dim l As Long
    Dim e As Long
    fs = lexFS(ls)
    ll = dydOf(ls) + DD_LABEL
    l = newlabelentry(ls, ll, name, ln, luaK_getlabel(fs))
    e = MemGetLong(ll + LL_ARR) + l * LD_SIZE
    If last <> 0 Then
        MemPutByte e + LD_NACTVAR, MemGetByte(MemGetLong(fs + FS_BL) + BL_NACTVAR)
    End If
    If solvegotos(ls, e) <> 0 Then
        luaK_codeABCk fs, OP_CLOSE, luaY_nvarstack(fs), 0, 0, 0
        createlabel = 1
    End If
End Function

' lparser.c:628  static void movegotosout (FuncState *fs, BlockCnt *bl)
Private Sub movegotosout(ByVal fs As Long, ByVal bl As Long)
    Dim gl As Long
    Dim i As Long
    Dim gt As Long
    gl = dydOf(fsLs(fs)) + DD_GT
    For i = MemGetLong(bl + BL_FIRSTGOTO) To MemGetLong(gl + LL_N) - 1
        gt = MemGetLong(gl + LL_ARR) + i * LD_SIZE
        If reglevel(fs, MemGetByte(gt + LD_NACTVAR)) > _
           reglevel(fs, MemGetByte(bl + BL_NACTVAR)) Then
            MemPutByte gt + LD_CLOSE, MemGetByte(gt + LD_CLOSE) Or _
                        MemGetByte(bl + BL_UPVAL)
        End If
        MemPutByte gt + LD_NACTVAR, MemGetByte(bl + BL_NACTVAR)
    Next i
End Sub

' lparser.c:642  static void enterblock (FuncState *fs, BlockCnt *bl, lu_byte isloop)
Private Sub enterblock(ByVal fs As Long, ByVal bl As Long, ByVal isloop As Long)
    Dim dyd As Long
    dyd = dydOf(fsLs(fs))
    MemPutByte bl + BL_ISLOOP, isloop
    MemPutByte bl + BL_NACTVAR, MemGetByte(fs + FS_NACTVAR)
    MemPutLong bl + BL_FIRSTLABEL, MemGetLong(dyd + DD_LABEL + LL_N)
    MemPutLong bl + BL_FIRSTGOTO, MemGetLong(dyd + DD_GT + LL_N)
    MemPutByte bl + BL_UPVAL, 0
    If MemGetLong(fs + FS_BL) <> 0 Then
        MemPutByte bl + BL_INSIDETBC, _
                   MemGetByte(MemGetLong(fs + FS_BL) + BL_INSIDETBC)
    Else
        MemPutByte bl + BL_INSIDETBC, 0
    End If
    MemPutLong bl + BL_PREVIOUS, MemGetLong(fs + FS_BL)
    MemPutLong fs + FS_BL, bl
End Sub

' lparser.c:658  static l_noret undefgoto (LexState *ls, Labeldesc *gt)
Private Sub undefgoto(ByVal ls As Long, ByVal gt As Long)
    Dim msg As String
    If MemGetLong(gt + LD_NAME) = luaS_newliteral(lexL(ls), "break") Then
        msg = CStringA(luaO_pushfstring1(lexL(ls), "break outside loop at line %d", _
                                         MemGetLong(gt + LD_LINE)))
    Else
        msg = CStringA(luaO_pushfstring2(lexL(ls), _
              "no visible label '%s' for <goto> at line %d", _
              CStringA(getstr(MemGetLong(gt + LD_NAME))), MemGetLong(gt + LD_LINE)))
    End If
    luaK_semerror ls, msg
End Sub

' lparser.c:672  static void leaveblock (FuncState *fs)
Private Sub leaveblock(ByVal fs As Long)
    Dim bl As Long
    Dim ls As Long
    Dim hasclose As Long
    Dim stklevel As Long
    Dim dyd As Long

    bl = MemGetLong(fs + FS_BL)
    ls = fsLs(fs)
    dyd = dydOf(ls)
    hasclose = 0
    stklevel = reglevel(fs, MemGetByte(bl + BL_NACTVAR))
    removevars fs, MemGetByte(bl + BL_NACTVAR)
    If MemGetByte(bl + BL_ISLOOP) <> 0 Then
        hasclose = createlabel(ls, luaS_newliteral(lexL(ls), "break"), 0, 0)
    End If
    If hasclose = 0 And MemGetLong(bl + BL_PREVIOUS) <> 0 And _
       MemGetByte(bl + BL_UPVAL) <> 0 Then
        luaK_codeABCk fs, OP_CLOSE, stklevel, 0, 0, 0
    End If
    MemPutByte fs + FS_FREEREG, stklevel And &HFF
    MemPutLong dyd + DD_LABEL + LL_N, MemGetLong(bl + BL_FIRSTLABEL)
    MemPutLong fs + FS_BL, MemGetLong(bl + BL_PREVIOUS)
    If MemGetLong(bl + BL_PREVIOUS) <> 0 Then
        movegotosout fs, bl
    ElseIf MemGetLong(bl + BL_FIRSTGOTO) < MemGetLong(dyd + DD_GT + LL_N) Then
        undefgoto ls, MemGetLong(dyd + DD_GT + LL_ARR) + _
                   MemGetLong(bl + BL_FIRSTGOTO) * LD_SIZE
    End If
End Sub

' lparser.c:698  static Proto *addprototype (LexState *ls)
Private Function addprototype(ByVal ls As Long) As Long
    Dim clp As Long
    Dim L As Long
    Dim fs As Long
    Dim f As Long
    Dim oldsize As Long
    Dim sz As Long
    Dim np As Long
    L = lexL(ls)
    fs = lexFS(ls)
    f = fsF(fs)
    np = MemGetLong(fs + FS_NP)
    If np >= MemGetLong(f + P_SIZEP) Then
        oldsize = MemGetLong(f + P_SIZEP)
        sz = oldsize
        MemPutLong f + P_P, growVec(L, MemGetLong(f + P_P), np, sz, 4, _
                        MAXARG_Bx, whatFunctions())
        MemPutLong f + P_SIZEP, sz
        Do While oldsize < MemGetLong(f + P_SIZEP)
            MemPutLong MemGetLong(f + P_P) + oldsize * 4, 0
            oldsize = oldsize + 1
        Loop
    End If
    clp = luaF_newproto(L)
    MemPutLong MemGetLong(f + P_P) + np * 4, clp
    MemPutLong fs + FS_NP, np + 1
    addprototype = clp
End Function

' lparser.c:722  static void codeclosure (LexState *ls, expdesc *v)
Private Sub codeclosure(ByVal ls As Long, ByVal v As Long)
    Dim fs As Long
    fs = MemGetLong(lexFS(ls) + FS_PREV)
    init_exp v, VRELOC, luaK_codeABx(fs, OP_CLOSURE, 0, MemGetLong(fs + FS_NP) - 1)
    luaK_exp2nextreg fs, v
End Sub

' lparser.c:729  static void open_func (LexState *ls, FuncState *fs, BlockCnt *bl)
Private Sub open_func(ByVal ls As Long, ByVal fs As Long, ByVal bl As Long)
    Dim f As Long
    f = fsF(fs)
    MemPutLong fs + FS_PREV, MemGetLong(ls + LEX_FS)
    MemPutLong fs + FS_LS, ls
    MemPutLong ls + LEX_FS, fs
    MemPutLong fs + FS_PC, 0
    MemPutLong fs + FS_PREVIOUSLINE, MemGetLong(f + P_LINEDEFINED)
    MemPutByte fs + FS_IWTHABS, 0
    MemPutLong fs + FS_LASTTARGET, 0
    MemPutByte fs + FS_FREEREG, 0
    MemPutLong fs + FS_NK, 0
    MemPutLong fs + FS_NABSLINEINFO, 0
    MemPutLong fs + FS_NP, 0
    MemPutByte fs + FS_NUPS, 0
    MemPutShort fs + FS_NDEBUGVARS, 0
    MemPutByte fs + FS_NACTVAR, 0
    MemPutByte fs + FS_NEEDCLOSE, 0
    MemPutLong fs + FS_FIRSTLOCAL, MemGetLong(dydOf(ls) + DD_ACTVAR_N)
    MemPutLong fs + FS_FIRSTLABEL, MemGetLong(dydOf(ls) + DD_LABEL + LL_N)
    MemPutLong fs + FS_BL, 0
    MemPutLong f + P_SOURCE, MemGetLong(ls + LEX_SOURCE)
    MemPutByte f + P_MAXSTACKSIZE, 2
    enterblock fs, bl, 0
End Sub

' lparser.c:756  static void close_func (LexState *ls)
Private Sub close_func(ByVal ls As Long)
    Dim L As Long
    Dim fs As Long
    Dim f As Long
    Dim sz As Long

    L = lexL(ls)
    fs = lexFS(ls)
    f = fsF(fs)
    luaK_ret fs, luaY_nvarstack(fs), 0
    leaveblock fs
    luaK_finish fs

    sz = MemGetLong(f + P_SIZECODE)
    MemPutLong f + P_CODE, luaM_shrinkvector(L, MemGetLong(f + P_CODE), _
                    VarPtr(sz), MemGetLong(fs + FS_PC), 4)
    MemPutLong f + P_SIZECODE, sz

    sz = MemGetLong(f + P_SIZELINEINFO)
    MemPutLong f + P_LINEINFO, luaM_shrinkvector(L, MemGetLong(f + P_LINEINFO), _
                    VarPtr(sz), MemGetLong(fs + FS_PC), 1)
    MemPutLong f + P_SIZELINEINFO, sz

    sz = MemGetLong(f + P_SIZEAbslineinfo)
    MemPutLong f + P_ABSLINEINFO, luaM_shrinkvector(L, MemGetLong(f + P_ABSLINEINFO), _
                    VarPtr(sz), MemGetLong(fs + FS_NABSLINEINFO), ALI_SIZE)
    MemPutLong f + P_SIZEAbslineinfo, sz

    sz = MemGetLong(f + P_SIZEK)
    MemPutLong f + P_K, luaM_shrinkvector(L, MemGetLong(f + P_K), VarPtr(sz), _
                    MemGetLong(fs + FS_NK), TV_SIZE)
    MemPutLong f + P_SIZEK, sz

    sz = MemGetLong(f + P_SIZEP)
    MemPutLong f + P_P, luaM_shrinkvector(L, MemGetLong(f + P_P), VarPtr(sz), _
                    MemGetLong(fs + FS_NP), 4)
    MemPutLong f + P_SIZEP, sz

    sz = MemGetLong(f + P_SIZELOCVARS)
    MemPutLong f + P_LOCVARS, luaM_shrinkvector(L, MemGetLong(f + P_LOCVARS), _
                    VarPtr(sz), MemGetShort(fs + FS_NDEBUGVARS), LV_SIZE)
    MemPutLong f + P_SIZELOCVARS, sz

    sz = MemGetLong(f + P_SIZEUPVALUES)
    MemPutLong f + P_UPVALUES, luaM_shrinkvector(L, MemGetLong(f + P_UPVALUES), _
                    VarPtr(sz), MemGetByte(fs + FS_NUPS), UVD_SIZE)
    MemPutLong f + P_SIZEUPVALUES, sz

    MemPutLong ls + LEX_FS, MemGetLong(fs + FS_PREV)
    luaC_checkGC L
End Sub

' lparser.c:788  static int block_follow (LexState *ls, int withuntil)
Private Function block_follow(ByVal ls As Long, ByVal withuntil As Long) As Boolean
    Select Case MemGetLong(ls + LEX_T)
        Case TK_ELSE, TK_ELSEIF, TK_END, TK_EOS
            block_follow = True
        Case TK_UNTIL
            block_follow = (withuntil <> 0)
        Case Else
            block_follow = False
    End Select
End Function

' lparser.c:799  static void statlist (LexState *ls)
Private Sub statlist(ByVal ls As Long)
    Do While Not block_follow(ls, 1)
        If MemGetLong(ls + LEX_T) = TK_RETURN Then
            statement ls
            Exit Sub
        End If
        statement ls
    Loop
End Sub

' lparser.c:811  static void fieldsel (LexState *ls, expdesc *v)
Private Sub fieldsel(ByVal ls As Long, ByVal v As Long)
    Dim fs As Long
    Dim key As Long
    fs = lexFS(ls)
    key = MemAllocZero(EXP_SIZE)
    luaK_exp2anyregup fs, v
    luaX_next ls
    codename ls, key
    luaK_indexed fs, v, key
    MemFree key
End Sub

' lparser.c:822  static void yindex (LexState *ls, expdesc *v)
Private Sub yindex(ByVal ls As Long, ByVal v As Long)
    luaX_next ls
    expr ls, v
    luaK_exp2val lexFS(ls), v
    checknext ls, Asc("]")
End Sub

'--- constructors ---------------------------------------------------------------

' lparser.c:847  static void recfield (LexState *ls, ConsControl *cc)
Private Sub recfield(ByVal ls As Long, ByVal cc As Long)
    Dim fs As Long
    Dim reg As Long
    Dim tab_ As Long
    Dim key As Long
    Dim val_ As Long

    fs = lexFS(ls)
    reg = MemGetByte(fs + FS_FREEREG)
    tab_ = MemAllocZero(EXP_SIZE)
    key = MemAllocZero(EXP_SIZE)
    val_ = MemAllocZero(EXP_SIZE)
    If MemGetLong(ls + LEX_T) = TK_NAME Then
        codename ls, key
    Else
        yindex ls, key
    End If
    checklimit fs, MemGetLong(cc + CC_NH), MAX_INT, "items in a constructor"
    MemPutLong cc + CC_NH, MemGetLong(cc + CC_NH) + 1
    checknext ls, Asc("=")
    MemCopy tab_, MemGetLong(cc + CC_T), EXP_SIZE
    luaK_indexed fs, tab_, key
    expr ls, val_
    luaK_storevar fs, tab_, val_
    MemPutByte fs + FS_FREEREG, reg
    MemFree val_
    MemFree key
    MemFree tab_
End Sub

' lparser.c:867  static void closelistfield (FuncState *fs, ConsControl *cc)
Private Sub closelistfield(ByVal fs As Long, ByVal cc As Long)
    Dim vp As Long
    Dim tp As Long
    vp = cc + CC_V
    If MemGetLong(vp + EXP_K) = VVOID Then Exit Sub
    luaK_exp2nextreg fs, vp
    MemPutLong vp + EXP_K, VVOID
    If MemGetLong(cc + CC_TOSTORE) = LFIELDS_PER_FLUSH Then
        tp = MemGetLong(cc + CC_T)
        luaK_setlist fs, MemGetLong(tp + EXP_U_INFO), MemGetLong(cc + CC_NA), _
                     MemGetLong(cc + CC_TOSTORE)
        MemPutLong cc + CC_NA, MemGetLong(cc + CC_NA) + MemGetLong(cc + CC_TOSTORE)
        MemPutLong cc + CC_TOSTORE, 0
    End If
End Sub

' lparser.c:879  static void lastlistfield (FuncState *fs, ConsControl *cc)
Private Sub lastlistfield(ByVal fs As Long, ByVal cc As Long)
    Dim vp As Long
    Dim tp As Long
    If MemGetLong(cc + CC_TOSTORE) = 0 Then Exit Sub
    vp = cc + CC_V
    tp = MemGetLong(cc + CC_T)
    If hasmultret(MemGetLong(vp + EXP_K)) Then
        luaK_setmultret fs, vp
        luaK_setlist fs, MemGetLong(tp + EXP_U_INFO), MemGetLong(cc + CC_NA), LUA_MULTRET
        MemPutLong cc + CC_NA, MemGetLong(cc + CC_NA) - 1
    Else
        If MemGetLong(vp + EXP_K) <> VVOID Then luaK_exp2nextreg fs, vp
        luaK_setlist fs, MemGetLong(tp + EXP_U_INFO), MemGetLong(cc + CC_NA), _
                     MemGetLong(cc + CC_TOSTORE)
    End If
    MemPutLong cc + CC_NA, MemGetLong(cc + CC_NA) + MemGetLong(cc + CC_TOSTORE)
End Sub

' lparser.c:895  static void listfield (LexState *ls, ConsControl *cc)
Private Sub listfield(ByVal ls As Long, ByVal cc As Long)
    expr ls, cc + CC_V
    MemPutLong cc + CC_TOSTORE, MemGetLong(cc + CC_TOSTORE) + 1
End Sub

' lparser.c:902  static void field (LexState *ls, ConsControl *cc)
Private Sub field(ByVal ls As Long, ByVal cc As Long)
    Select Case MemGetLong(ls + LEX_T)
        Case TK_NAME
            If luaX_lookahead(ls) <> Asc("=") Then
                listfield ls, cc
            Else
                recfield ls, cc
            End If
        Case Asc("[")
            recfield ls, cc
        Case Else
            listfield ls, cc
    End Select
End Sub

' lparser.c:924  static void constructor (LexState *ls, expdesc *t)
Private Sub constructor(ByVal ls As Long, ByVal t As Long)
    Dim fs As Long
    Dim ln As Long
    Dim pc As Long
    Dim cc As Long
    Dim tp As Long

    fs = lexFS(ls)
    ln = MemGetLong(ls + LEX_LINENUMBER)
    pc = luaK_codeABCk(fs, OP_NEWTABLE, 0, 0, 0, 0)
    cc = MemAllocZero(CC_SIZE)
    luaK_code fs, 0
    MemPutLong cc + CC_NA, 0
    MemPutLong cc + CC_NH, 0
    MemPutLong cc + CC_TOSTORE, 0
    MemPutLong cc + CC_T, t
    init_exp t, VNONRELOC, MemGetByte(fs + FS_FREEREG)
    luaK_reserveregs fs, 1
    init_exp cc + CC_V, VVOID, 0
    checknext ls, Asc("{")
    Do
        If MemGetLong(ls + LEX_T) = Asc("}") Then Exit Do
        closelistfield fs, cc
        field ls, cc
    Loop While testnext(ls, Asc(",")) Or testnext(ls, Asc(";"))
    check_match ls, Asc("}"), Asc("{"), ln
    lastlistfield fs, cc
    tp = MemGetLong(cc + CC_T)
    luaK_settablesize fs, pc, MemGetLong(tp + EXP_U_INFO), MemGetLong(cc + CC_NA), _
                      MemGetLong(cc + CC_NH)
    MemFree cc
End Sub

'--- functions ------------------------------------------------------------------

' lparser.c:952  static void setvararg (FuncState *fs, int nparams)
Private Sub setvararg(ByVal fs As Long, ByVal nparams As Long)
    MemPutByte fsF(fs) + P_IS_VARARG, 1
    luaK_codeABCk fs, OP_VARARGPREP, nparams, 0, 0, 0
End Sub

' lparser.c:958  static void parlist (LexState *ls)
Private Sub parlist(ByVal ls As Long)
    Dim fs As Long
    Dim f As Long
    Dim nparams As Long
    Dim isvararg As Long

    fs = lexFS(ls)
    f = fsF(fs)
    nparams = 0
    isvararg = 0
    If MemGetLong(ls + LEX_T) <> Asc(")") Then
        Do
            Select Case MemGetLong(ls + LEX_T)
                Case TK_NAME
                    new_localvar ls, str_checkname(ls)
                    nparams = nparams + 1
                Case TK_DOTS
                    luaX_next ls
                    isvararg = 1
                Case Else
                    luaX_syntaxerror ls, "<name> or '...' expected"
            End Select
        Loop While isvararg = 0 And testnext(ls, Asc(","))
    End If
    adjustlocalvars ls, nparams
    MemPutByte f + P_NUMPARAMS, MemGetByte(fs + FS_NACTVAR)
    If isvararg <> 0 Then setvararg fs, MemGetByte(f + P_NUMPARAMS)
    luaK_reserveregs fs, MemGetByte(fs + FS_NACTVAR)
End Sub

' lparser.c:989  static void body (LexState *ls, expdesc *e, int ismethod, int line)
Private Sub body(ByVal ls As Long, ByVal e As Long, ByVal ismethod As Long, _
                 ByVal ln As Long)
    Dim new_fs As Long
    Dim bl As Long
    Dim f As Long

    new_fs = MemAllocZero(FS_SIZE)
    bl = MemAllocZero(BL_SIZE)
    f = addprototype(ls)
    MemPutLong new_fs + FS_F, f
    MemPutLong f + P_LINEDEFINED, ln
    open_func ls, new_fs, bl
    checknext ls, Asc("(")
    If ismethod <> 0 Then
        new_localvarliteral ls, "self"
        adjustlocalvars ls, 1
    End If
    parlist ls
    checknext ls, Asc(")")
    statlist ls
    MemPutLong f + P_LASTLINEDEFINED, MemGetLong(ls + LEX_LINENUMBER)
    check_match ls, TK_END, TK_FUNCTION, ln
    codeclosure ls, e
    close_func ls
    MemFree bl
    MemFree new_fs
End Sub

' lparser.c:1011  static int explist (LexState *ls, expdesc *v)
Private Function explist(ByVal ls As Long, ByVal v As Long) As Long
    Dim n As Long
    n = 1
    expr ls, v
    Do While testnext(ls, Asc(","))
        luaK_exp2nextreg lexFS(ls), v
        expr ls, v
        n = n + 1
    Loop
    explist = n
End Function

' lparser.c:1024  static void funcargs (LexState *ls, expdesc *f)
Private Sub funcargs(ByVal ls As Long, ByVal f As Long)
    Dim fs As Long
    Dim args As Long
    Dim base As Long
    Dim nparams As Long
    Dim ln As Long

    fs = lexFS(ls)
    args = MemAllocZero(EXP_SIZE)
    ln = MemGetLong(ls + LEX_LINENUMBER)
    Select Case MemGetLong(ls + LEX_T)
        Case Asc("(")
            luaX_next ls
            If MemGetLong(ls + LEX_T) = Asc(")") Then
                MemPutLong args + EXP_K, VVOID
            Else
                explist ls, args
                If hasmultret(MemGetLong(args + EXP_K)) Then luaK_setmultret fs, args
            End If
            check_match ls, Asc(")"), Asc("("), ln
        Case Asc("{")
            constructor ls, args
        Case TK_STRING
            codestring args, MemGetLong(ls + LEX_T + 8)
            luaX_next ls
        Case Else
            luaX_syntaxerror ls, "function arguments expected"
    End Select
    base = MemGetLong(f + EXP_U_INFO)
    If hasmultret(MemGetLong(args + EXP_K)) Then
        nparams = LUA_MULTRET
    Else
        If MemGetLong(args + EXP_K) <> VVOID Then luaK_exp2nextreg fs, args
        nparams = MemGetByte(fs + FS_FREEREG) - (base + 1)
    End If
    init_exp f, VCALL, luaK_codeABCk(fs, OP_CALL, base, nparams + 1, 2, 0)
    luaK_fixline fs, ln
    MemPutByte fs + FS_FREEREG, base + 1
    MemFree args
End Sub

'--- expressions ----------------------------------------------------------------

' lparser.c:1080  static void primaryexp (LexState *ls, expdesc *v)
Private Sub primaryexp(ByVal ls As Long, ByVal v As Long)
    Dim ln As Long
    Select Case MemGetLong(ls + LEX_T)
        Case Asc("(")
            ln = MemGetLong(ls + LEX_LINENUMBER)
            luaX_next ls
            expr ls, v
            check_match ls, Asc(")"), Asc("("), ln
            luaK_dischargevars lexFS(ls), v
        Case TK_NAME
            singlevar ls, v
        Case Else
            luaX_syntaxerror ls, "unexpected symbol"
    End Select
End Sub

' lparser.c:1102  static void suffixedexp (LexState *ls, expdesc *v)
Private Sub suffixedexp(ByVal ls As Long, ByVal v As Long)
    Dim fs As Long
    Dim key As Long

    fs = lexFS(ls)
    primaryexp ls, v
    Do
        Select Case MemGetLong(ls + LEX_T)
            Case Asc(".")
                fieldsel ls, v
            Case Asc("[")
                key = MemAllocZero(EXP_SIZE)
                luaK_exp2anyregup fs, v
                yindex ls, key
                luaK_indexed fs, v, key
                MemFree key
            Case Asc(":")
                key = MemAllocZero(EXP_SIZE)
                luaX_next ls
                codename ls, key
                luaK_self fs, v, key
                funcargs ls, v
                MemFree key
            Case Asc("("), TK_STRING, Asc("{")
                luaK_exp2nextreg fs, v
                funcargs ls, v
            Case Else
                Exit Sub
        End Select
    Loop
End Sub

' lparser.c:1139  static void simpleexp (LexState *ls, expdesc *v)
Private Sub simpleexp(ByVal ls As Long, ByVal v As Long)
    Dim fs As Long
    Select Case MemGetLong(ls + LEX_T)
        Case TK_FLT
            init_exp v, VKFLT, 0
            MemPutDouble v + EXP_U_NVAL, MemGetDouble(ls + LEX_T + 8)
        Case TK_INT
            init_exp v, VKINT, 0
            MemPutLong v + EXP_U_IVAL, MemGetLong(ls + LEX_T + 8)
            MemPutLong v + EXP_U_IVAL + 4, MemGetLong(ls + LEX_T + 12)
        Case TK_STRING
            codestring v, MemGetLong(ls + LEX_T + 8)
        Case TK_NIL
            init_exp v, VNIL, 0
        Case TK_TRUE
            init_exp v, VTRUE, 0
        Case TK_FALSE
            init_exp v, VFALSE, 0
        Case TK_DOTS
            fs = lexFS(ls)
            check_condition ls, (MemGetByte(fsF(fs) + P_IS_VARARG) <> 0), _
                "cannot use '...' outside a vararg function"
            init_exp v, VVARARG, luaK_codeABCk(fs, OP_VARARG, 0, 0, 1, 0)
        Case Asc("{")
            constructor ls, v
            Exit Sub
        Case TK_FUNCTION
            luaX_next ls
            body ls, v, 0, MemGetLong(ls + LEX_LINENUMBER)
            Exit Sub
        Case Else
            suffixedexp ls, v
            Exit Sub
    End Select
    luaX_next ls
End Sub

' lparser.c:1194  static UnOpr getunopr (int op)
Private Function getunopr(ByVal op As Long) As Long
    Select Case op
        Case TK_NOT
            getunopr = OPR_NOT
        Case Asc("-")
            getunopr = OPR_MINUS
        Case Asc("~")
            getunopr = OPR_BNOT
        Case Asc("#")
            getunopr = OPR_LEN
        Case Else
            getunopr = OPR_NOUNOPR
    End Select
End Function

' lparser.c:1205  static BinOpr getbinopr (int op)
Private Function getbinopr(ByVal op As Long) As Long
    Select Case op
        Case Asc("+")
            getbinopr = OPR_ADD
        Case Asc("-")
            getbinopr = OPR_SUB
        Case Asc("*")
            getbinopr = OPR_MUL
        Case Asc("%")
            getbinopr = OPR_MOD
        Case Asc("^")
            getbinopr = OPR_POW
        Case Asc("/")
            getbinopr = OPR_DIV
        Case TK_IDIV
            getbinopr = OPR_IDIV
        Case Asc("&")
            getbinopr = OPR_BAND
        Case Asc("|")
            getbinopr = OPR_BOR
        Case Asc("~")
            getbinopr = OPR_BXOR
        Case TK_SHL
            getbinopr = OPR_SHL
        Case TK_SHR
            getbinopr = OPR_SHR
        Case TK_CONCAT
            getbinopr = OPR_CONCAT
        Case TK_NE
            getbinopr = OPR_NE
        Case TK_EQ
            getbinopr = OPR_EQ
        Case Asc("<")
            getbinopr = OPR_LT
        Case TK_LE
            getbinopr = OPR_LE
        Case Asc(">")
            getbinopr = OPR_GT
        Case TK_GE
            getbinopr = OPR_GE
        Case TK_AND
            getbinopr = OPR_AND
        Case TK_OR
            getbinopr = OPR_OR
        Case Else
            getbinopr = OPR_NOBINOPR
    End Select
End Function

' lparser.c:1259  static BinOpr subexpr (LexState *ls, expdesc *v, int limit)
Private Function subexpr(ByVal ls As Long, ByVal v As Long, ByVal limit As Long) As Long
    Dim op As Long
    Dim uop As Long
    Dim v2 As Long
    Dim nextop As Long
    Dim ln As Long

    enterlevel ls
    uop = getunopr(MemGetLong(ls + LEX_T))
    If uop <> OPR_NOUNOPR Then
        ln = MemGetLong(ls + LEX_LINENUMBER)
        luaX_next ls
        subexpr ls, v, UNARY_PRIORITY
        luaK_prefix lexFS(ls), uop, v, ln
    Else
        simpleexp ls, v
    End If
    op = getbinopr(MemGetLong(ls + LEX_T))
    Do While op <> OPR_NOBINOPR And prioLeft(op) > limit
        v2 = MemAllocZero(EXP_SIZE)
        ln = MemGetLong(ls + LEX_LINENUMBER)
        luaX_next ls
        luaK_infix lexFS(ls), op, v
        nextop = subexpr(ls, v2, prioRight(op))
        luaK_posfix lexFS(ls), op, v, v2, ln
        MemFree v2
        op = nextop
    Loop
    leavelevel ls
    subexpr = op
End Function

' lparser.c:1289  static void expr (LexState *ls, expdesc *v)
Private Sub expr(ByVal ls As Long, ByVal v As Long)
    subexpr ls, v, 0
End Sub

'===============================================================================
' statements
'===============================================================================

' lparser.c:1304  static void block (LexState *ls)
Private Sub block(ByVal ls As Long)
    Dim fs As Long
    Dim bl As Long
    fs = lexFS(ls)
    bl = MemAllocZero(BL_SIZE)
    enterblock fs, bl, 0
    statlist ls
    leaveblock fs
    MemFree bl
End Sub

' lparser.c:1330  static void check_conflict (LexState *ls, LHS_assign *lh,
'                                          expdesc *v)
Private Sub check_conflict(ByVal ls As Long, ByVal lh As Long, ByVal v As Long)
    Dim fs As Long
    Dim extra As Long
    Dim conflict As Long
    Dim lv As Long

    fs = lexFS(ls)
    extra = MemGetByte(fs + FS_FREEREG)
    conflict = 0
    Do While lh <> 0
        lv = lh + LHS_V
        If vkisindexed(MemGetLong(lv + EXP_K)) Then
            If MemGetLong(lv + EXP_K) = VINDEXUP Then
                If MemGetLong(v + EXP_K) = VUPVAL And _
                   MemGetByte(lv + EXP_U_IND_T) = MemGetLong(v + EXP_U_INFO) Then
                    conflict = 1
                    MemPutLong lv + EXP_K, VINDEXSTR
                    MemPutByte lv + EXP_U_IND_T, extra
                End If
            Else
                If MemGetLong(v + EXP_K) = VLOCAL And _
                   MemGetByte(lv + EXP_U_IND_T) = MemGetByte(v + EXP_U_VAR_RIDX) Then
                    conflict = 1
                    MemPutByte lv + EXP_U_IND_T, extra
                End If
                If MemGetLong(lv + EXP_K) = VINDEXED And _
                   MemGetLong(v + EXP_K) = VLOCAL And _
                   MemGetShort(lv + EXP_U_IND_IDX) = MemGetByte(v + EXP_U_VAR_RIDX) Then
                    conflict = 1
                    MemPutShort lv + EXP_U_IND_IDX, extra
                End If
            End If
        End If
        lh = MemGetLong(lh + LHS_PREV)
    Loop
    If conflict <> 0 Then
        If MemGetLong(v + EXP_K) = VLOCAL Then
            luaK_codeABCk fs, OP_MOVE, extra, MemGetByte(v + EXP_U_VAR_RIDX), 0, 0
        Else
            luaK_codeABCk fs, OP_GETUPVAL, extra, MemGetLong(v + EXP_U_INFO), 0, 0
        End If
        luaK_reserveregs fs, 1
    End If
End Sub

' lparser.c:1374  static void restassign (LexState *ls, LHS_assign *lh, int nvars)
Private Sub restassign(ByVal ls As Long, ByVal lh As Long, ByVal nvars As Long)
    Dim e As Long
    Dim nv As Long
    Dim nexps As Long

    e = MemAllocZero(EXP_SIZE)
    check_condition ls, vkisvar(MemGetLong(lh + LHS_V + EXP_K)), "syntax error"
    check_readonly ls, lh + LHS_V
    If testnext(ls, Asc(",")) Then
        nv = MemAllocZero(LHS_SIZE)
        MemPutLong nv + LHS_PREV, lh
        suffixedexp ls, nv + LHS_V
        If Not vkisindexed(MemGetLong(nv + LHS_V + EXP_K)) Then
            check_conflict ls, lh, nv + LHS_V
        End If
        enterlevel ls
        restassign ls, nv, nvars + 1
        leavelevel ls
        MemFree nv
    Else
        checknext ls, Asc("=")
        nexps = explist(ls, e)
        If nexps <> nvars Then
            adjust_assign ls, nvars, nexps, e
        Else
            luaK_setoneret lexFS(ls), e
            luaK_storevar lexFS(ls), lh + LHS_V, e
            MemFree e
            Exit Sub
        End If
    End If
    init_exp e, VNONRELOC, MemGetByte(lexFS(ls) + FS_FREEREG) - 1
    luaK_storevar lexFS(ls), lh + LHS_V, e
    MemFree e
End Sub

' lparser.c:1405  static int cond (LexState *ls)
Private Function cond(ByVal ls As Long) As Long
    Dim v As Long
    v = MemAllocZero(EXP_SIZE)
    expr ls, v
    If MemGetLong(v + EXP_K) = VNIL Then MemPutLong v + EXP_K, VFALSE
    luaK_goiftrue lexFS(ls), v
    cond = MemGetLong(v + EXP_F)
    MemFree v
End Function

' lparser.c:1415  static void gotostat (LexState *ls)
Private Sub gotostat(ByVal ls As Long)
    Dim fs As Long
    Dim ln As Long
    Dim name As Long
    Dim lb As Long
    Dim lblevel As Long

    fs = lexFS(ls)
    ln = MemGetLong(ls + LEX_LINENUMBER)
    name = str_checkname(ls)
    lb = findlabel(ls, name)
    If lb = 0 Then
        newgotoentry ls, name, ln, luaK_jump(fs)
    Else
        lblevel = reglevel(fs, MemGetByte(lb + LD_NACTVAR))
        If luaY_nvarstack(fs) > lblevel Then
            luaK_codeABCk fs, OP_CLOSE, lblevel, 0, 0, 0
        End If
        luaK_patchlist fs, luaK_jump(fs), MemGetLong(lb + LD_PC)
    End If
End Sub

' lparser.c:1437  static void breakstat (LexState *ls)
Private Sub breakstat(ByVal ls As Long)
    Dim ln As Long
    ln = MemGetLong(ls + LEX_LINENUMBER)
    luaX_next ls
    newgotoentry ls, luaS_newliteral(lexL(ls), "break"), ln, luaK_jump(lexFS(ls))
End Sub

' lparser.c:1447  static void checkrepeated (LexState *ls, TString *name)
Private Sub checkrepeated(ByVal ls As Long, ByVal name As Long)
    Dim lb As Long
    lb = findlabel(ls, name)
    If lb <> 0 Then
        luaK_semerror ls, CStringA(luaO_pushfstring2(lexL(ls), _
            "label '%s' already defined on line %d", _
            CStringA(getstr(name)), MemGetLong(lb + LD_LINE)))
    End If
End Sub

' lparser.c:1457  static void labelstat (LexState *ls, TString *name, int line)
Private Sub labelstat(ByVal ls As Long, ByVal name As Long, ByVal ln As Long)
    checknext ls, TK_DBCOLON
    Do While MemGetLong(ls + LEX_T) = Asc(";") Or MemGetLong(ls + LEX_T) = TK_DBCOLON
        statement ls
    Loop
    checkrepeated ls, name
    createlabel ls, name, ln, block_follow(ls, 0)
End Sub

' lparser.c:1467  static void whilestat (LexState *ls, int line)
Private Sub whilestat(ByVal ls As Long, ByVal ln As Long)
    Dim fs As Long
    Dim whileinit As Long
    Dim condexit As Long
    Dim bl As Long

    fs = lexFS(ls)
    bl = MemAllocZero(BL_SIZE)
    luaX_next ls
    whileinit = luaK_getlabel(fs)
    condexit = cond(ls)
    enterblock fs, bl, 1
    checknext ls, TK_DO
    block ls
    luaK_jumpto fs, whileinit
    check_match ls, TK_END, TK_WHILE, ln
    leaveblock fs
    luaK_patchtohere fs, condexit
    MemFree bl
End Sub

' lparser.c:1486  static void repeatstat (LexState *ls, int line)
Private Sub repeatstat(ByVal ls As Long, ByVal ln As Long)
    Dim condexit As Long
    Dim fs As Long
    Dim repeat_init As Long
    Dim bl1 As Long
    Dim bl2 As Long
    Dim exitj As Long

    fs = lexFS(ls)
    bl1 = MemAllocZero(BL_SIZE)
    bl2 = MemAllocZero(BL_SIZE)
    repeat_init = luaK_getlabel(fs)
    enterblock fs, bl1, 1
    enterblock fs, bl2, 0
    luaX_next ls
    statlist ls
    check_match ls, TK_UNTIL, TK_REPEAT, ln
    condexit = cond(ls)
    leaveblock fs
    If MemGetByte(bl2 + BL_UPVAL) <> 0 Then
        exitj = luaK_jump(fs)
        luaK_patchtohere fs, condexit
        luaK_codeABCk fs, OP_CLOSE, reglevel(fs, MemGetByte(bl2 + BL_NACTVAR)), 0, 0, 0
        condexit = luaK_jump(fs)
        luaK_patchtohere fs, exitj
    End If
    luaK_patchlist fs, condexit, repeat_init
    leaveblock fs
    MemFree bl2
    MemFree bl1
End Sub

' lparser.c:1516  static void exp1 (LexState *ls)
Private Sub exp1(ByVal ls As Long)
    Dim e As Long
    e = MemAllocZero(EXP_SIZE)
    expr ls, e
    luaK_exp2nextreg lexFS(ls), e
    MemFree e
End Sub

' lparser.c:1529  static void fixforjump (FuncState *fs, int pc, int dest, int back)
Private Sub fixforjump(ByVal fs As Long, ByVal pc As Long, ByVal dest As Long, _
                       ByVal back As Long)
    Dim jmp As Long
    Dim offset As Long
    Dim ins As Long
    jmp = MemGetLong(fsF(fs) + P_CODE) + pc * 4
    offset = dest - (pc + 1)
    If back <> 0 Then offset = -offset
    If offset > MAXARG_Bx Then
        luaX_syntaxerror fsLs(fs), "control structure too long"
    End If
    ins = MemGetLong(jmp)
    SETARG_Bx ins, offset
    MemPutLong jmp, ins
End Sub

' lparser.c:1543  static void forbody (LexState *ls, int base, int line,
'                                       int nvars, int isgen)
Private Sub forbody(ByVal ls As Long, ByVal base As Long, ByVal ln As Long, _
                    ByVal nvars As Long, ByVal isgen As Long)
    Dim bl As Long
    Dim fs As Long
    Dim prep As Long
    Dim endfor As Long
    Dim forprep As Long
    Dim forloop As Long

    fs = lexFS(ls)
    bl = MemAllocZero(BL_SIZE)
    If isgen <> 0 Then forprep = OP_TFORPREP Else forprep = OP_FORPREP
    checknext ls, TK_DO
    prep = luaK_codeABx(fs, forprep, base, 0)
    enterblock fs, bl, 0
    adjustlocalvars ls, nvars
    luaK_reserveregs fs, nvars
    block ls
    leaveblock fs
    fixforjump fs, prep, luaK_getlabel(fs), 0
    If isgen <> 0 Then
        luaK_codeABCk fs, OP_TFORCALL, base, 0, nvars, 0
        luaK_fixline fs, ln
    End If
    If isgen <> 0 Then forloop = OP_TFORLOOP Else forloop = OP_FORLOOP
    endfor = luaK_codeABx(fs, forloop, base, 0)
    fixforjump fs, endfor, prep + 1, 1
    luaK_fixline fs, ln
    MemFree bl
End Sub

' lparser.c:1568  static void fornum (LexState *ls, TString *varname, int line)
Private Sub fornum(ByVal ls As Long, ByVal varname As Long, ByVal ln As Long)
    Dim fs As Long
    Dim base As Long
    fs = lexFS(ls)
    base = MemGetByte(fs + FS_FREEREG)
    new_localvarliteral ls, "(for state)"
    new_localvarliteral ls, "(for state)"
    new_localvarliteral ls, "(for state)"
    new_localvar ls, varname
    checknext ls, Asc("=")
    exp1 ls
    checknext ls, Asc(",")
    exp1 ls
    If testnext(ls, Asc(",")) Then
        exp1 ls
    Else
        luaK_int fs, MemGetByte(fs + FS_FREEREG), I64FromLong(1)
        luaK_reserveregs fs, 1
    End If
    adjustlocalvars ls, 3
    forbody ls, base, ln, 1, 0
End Sub

' lparser.c:1591  static void forlist (LexState *ls, TString *indexname)
Private Sub forlist(ByVal ls As Long, ByVal indexname As Long)
    Dim fs As Long
    Dim e As Long
    Dim nvars As Long
    Dim ln As Long
    Dim base As Long

    fs = lexFS(ls)
    e = MemAllocZero(EXP_SIZE)
    nvars = 5
    base = MemGetByte(fs + FS_FREEREG)
    new_localvarliteral ls, "(for state)"
    new_localvarliteral ls, "(for state)"
    new_localvarliteral ls, "(for state)"
    new_localvarliteral ls, "(for state)"
    new_localvar ls, indexname
    Do While testnext(ls, Asc(","))
        new_localvar ls, str_checkname(ls)
        nvars = nvars + 1
    Loop
    checknext ls, TK_IN
    ln = MemGetLong(ls + LEX_LINENUMBER)
    adjust_assign ls, 4, explist(ls, e), e
    adjustlocalvars ls, 4
    marktobeclosed fs
    luaK_checkstack fs, 3
    forbody ls, base, ln, nvars - 4, 1
    MemFree e
End Sub

' lparser.c:1619  static void forstat (LexState *ls, int line)
Private Sub forstat(ByVal ls As Long, ByVal ln As Long)
    Dim fs As Long
    Dim varname As Long
    Dim bl As Long

    fs = lexFS(ls)
    bl = MemAllocZero(BL_SIZE)
    enterblock fs, bl, 1
    luaX_next ls
    varname = str_checkname(ls)
    Select Case MemGetLong(ls + LEX_T)
        Case Asc("=")
            fornum ls, varname, ln
        Case Asc(","), TK_IN
            forlist ls, varname
        Case Else
            luaX_syntaxerror ls, "'=' or 'in' expected"
    End Select
    check_match ls, TK_END, TK_FOR, ln
    leaveblock fs
    MemFree bl
End Sub

' lparser.c:1637  static void test_then_block (LexState *ls, int *escapelist)
Private Sub test_then_block(ByVal ls As Long, ByRef escapelist As Long)
    Dim bl As Long
    Dim fs As Long
    Dim v As Long
    Dim jf As Long
    Dim ln As Long

    fs = lexFS(ls)
    bl = MemAllocZero(BL_SIZE)
    v = MemAllocZero(EXP_SIZE)
    luaX_next ls
    expr ls, v
    checknext ls, TK_THEN
    If MemGetLong(ls + LEX_T) = TK_BREAK Then
        ln = MemGetLong(ls + LEX_LINENUMBER)
        luaK_goiffalse fs, v
        luaX_next ls
        enterblock fs, bl, 0
        newgotoentry ls, luaS_newliteral(lexL(ls), "break"), ln, MemGetLong(v + EXP_T)
        Do While testnext(ls, Asc(";"))
        Loop
        If block_follow(ls, 0) Then
            leaveblock fs
            MemFree v
            MemFree bl
            Exit Sub
        Else
            jf = luaK_jump(fs)
        End If
    Else
        luaK_goiftrue fs, v
        enterblock fs, bl, 0
        jf = MemGetLong(v + EXP_F)
    End If
    statlist ls
    leaveblock fs
    If MemGetLong(ls + LEX_T) = TK_ELSE Or MemGetLong(ls + LEX_T) = TK_ELSEIF Then
        luaK_concat fs, escapelist, luaK_jump(fs)
    End If
    luaK_patchtohere fs, jf
    MemFree v
    MemFree bl
End Sub

' lparser.c:1674  static void ifstat (LexState *ls, int line)
Private Sub ifstat(ByVal ls As Long, ByVal ln As Long)
    Dim fs As Long
    Dim escapelist As Long
    fs = lexFS(ls)
    escapelist = NO_JUMP
    test_then_block ls, escapelist
    Do While MemGetLong(ls + LEX_T) = TK_ELSEIF
        test_then_block ls, escapelist
    Loop
    If testnext(ls, TK_ELSE) Then block ls
    check_match ls, TK_END, TK_IF, ln
    luaK_patchtohere fs, escapelist
End Sub

' lparser.c:1688  static void localfunc (LexState *ls)
Private Sub localfunc(ByVal ls As Long)
    Dim b As Long
    Dim fs As Long
    Dim fvar As Long
    fs = lexFS(ls)
    b = MemAllocZero(EXP_SIZE)
    fvar = MemGetByte(fs + FS_NACTVAR)
    new_localvar ls, str_checkname(ls)
    adjustlocalvars ls, 1
    body ls, b, 0, MemGetLong(ls + LEX_LINENUMBER)
    MemPutLong localdebuginfo(fs, fvar) + LV_STARTPC, MemGetLong(fs + FS_PC)
    MemFree b
End Sub

' lparser.c:1700  static int getlocalattribute (LexState *ls)
Private Function getlocalattribute(ByVal ls As Long) As Long
    Dim attr As String
    If testnext(ls, Asc("<")) Then
        attr = CStringA(getstr(str_checkname(ls)))
        checknext ls, Asc(">")
        If attr = "const" Then
            getlocalattribute = RDKCONST
        ElseIf attr = "close" Then
            getlocalattribute = RDKTOCLOSE
        Else
            luaK_semerror ls, CStringA(luaO_pushfstring1(lexL(ls), _
                "unknown attribute '%s'", attr))
        End If
    Else
        getlocalattribute = VDKREG
    End If
End Function

' lparser.c:1717  static void checktoclose (FuncState *fs, int level)
Private Sub checktoclose(ByVal fs As Long, ByVal level As Long)
    If level <> -1 Then
        marktobeclosed fs
        luaK_codeABCk fs, OP_TBC, reglevel(fs, level), 0, 0, 0
    End If
End Sub

' lparser.c:1725  static void localstat (LexState *ls)
Private Sub localstat(ByVal ls As Long)
    Dim fs As Long
    Dim toclose As Long
    Dim var As Long
    Dim vidx As Long
    Dim kind As Long
    Dim nvars As Long
    Dim nexps As Long
    Dim e As Long

    fs = lexFS(ls)
    e = MemAllocZero(EXP_SIZE)
    toclose = -1
    nvars = 0
    Do
        vidx = new_localvar(ls, str_checkname(ls))
        kind = getlocalattribute(ls)
        MemPutByte getlocalvardesc(fs, vidx) + VD_KIND, kind
        If kind = RDKTOCLOSE Then
            If toclose <> -1 Then
                luaK_semerror ls, "multiple to-be-closed variables in local list"
            End If
            toclose = MemGetByte(fs + FS_NACTVAR) + nvars
        End If
        nvars = nvars + 1
    Loop While testnext(ls, Asc(","))
    If testnext(ls, Asc("=")) Then
        nexps = explist(ls, e)
    Else
        MemPutLong e + EXP_K, VVOID
        nexps = 0
    End If
    var = getlocalvardesc(fs, vidx)
    If nvars = nexps And MemGetByte(var + VD_KIND) = RDKCONST Then
        If luaK_exp2const(fs, e, var + VD_K) Then
            MemPutByte var + VD_KIND, RDKCTC
            adjustlocalvars ls, nvars - 1
            MemPutByte fs + FS_NACTVAR, MemGetByte(fs + FS_NACTVAR) + 1
            checktoclose fs, toclose
            MemFree e
            Exit Sub
        End If
    End If
    adjust_assign ls, nvars, nexps, e
    adjustlocalvars ls, nvars
    checktoclose fs, toclose
    MemFree e
End Sub

' lparser.c:1767  static int funcname (LexState *ls, expdesc *v)
Private Function funcname(ByVal ls As Long, ByVal v As Long) As Long
    Dim ismethod As Long
    ismethod = 0
    singlevar ls, v
    Do While MemGetLong(ls + LEX_T) = Asc(".")
        fieldsel ls, v
    Loop
    If MemGetLong(ls + LEX_T) = Asc(":") Then
        ismethod = 1
        fieldsel ls, v
    End If
    funcname = ismethod
End Function

' lparser.c:1781  static void funcstat (LexState *ls, int line)
Private Sub funcstat(ByVal ls As Long, ByVal ln As Long)
    Dim ismethod As Long
    Dim v As Long
    Dim b As Long
    v = MemAllocZero(EXP_SIZE)
    b = MemAllocZero(EXP_SIZE)
    luaX_next ls
    ismethod = funcname(ls, v)
    body ls, b, ismethod, ln
    check_readonly ls, v
    luaK_storevar lexFS(ls), v, b
    luaK_fixline lexFS(ls), ln
    MemFree b
    MemFree v
End Sub

' lparser.c:1794  static void exprstat (LexState *ls)
Private Sub exprstat(ByVal ls As Long)
    Dim fs As Long
    Dim v As Long
    Dim inst As Long
    Dim ins As Long

    fs = lexFS(ls)
    v = MemAllocZero(LHS_SIZE)
    suffixedexp ls, v + LHS_V
    If MemGetLong(ls + LEX_T) = Asc("=") Or MemGetLong(ls + LEX_T) = Asc(",") Then
        MemPutLong v + LHS_PREV, 0
        restassign ls, v, 1
    Else
        check_condition ls, (MemGetLong(v + LHS_V + EXP_K) = VCALL), "syntax error"
        inst = MemGetLong(fsF(fs) + P_CODE) + MemGetLong(v + LHS_V + EXP_U_INFO) * 4
        ins = MemGetLong(inst)
        SETARG_C ins, 1
        MemPutLong inst, ins
    End If
    MemFree v
End Sub

' lparser.c:1812  static void retstat (LexState *ls)
Private Sub retstat(ByVal ls As Long)
    Dim fs As Long
    Dim e As Long
    Dim nret As Long
    Dim first As Long
    Dim pc As Long
    Dim ins As Long

    fs = lexFS(ls)
    e = MemAllocZero(EXP_SIZE)
    first = luaY_nvarstack(fs)
    If block_follow(ls, 1) Or MemGetLong(ls + LEX_T) = Asc(";") Then
        nret = 0
    Else
        nret = explist(ls, e)
        If hasmultret(MemGetLong(e + EXP_K)) Then
            luaK_setmultret fs, e
            If MemGetLong(e + EXP_K) = VCALL And nret = 1 And _
               MemGetByte(MemGetLong(fs + FS_BL) + BL_INSIDETBC) = 0 Then
                pc = instrPtr(fs, e)
                ins = MemGetLong(pc)
                SET_OPCODE ins, OP_TAILCALL
                MemPutLong pc, ins
            End If
            nret = LUA_MULTRET
        Else
            If nret = 1 Then
                first = luaK_exp2anyreg(fs, e)
            Else
                luaK_exp2nextreg fs, e
            End If
        End If
    End If
    luaK_ret fs, first, nret
    testnext ls, Asc(";")
    MemFree e
End Sub

' lparser.c:1844  static void statement (LexState *ls)
Private Sub statement(ByVal ls As Long)
    Dim ln As Long
    Dim fs As Long
    ln = MemGetLong(ls + LEX_LINENUMBER)
    fs = lexFS(ls)
    enterlevel ls
    Select Case MemGetLong(ls + LEX_T)
        Case Asc(";")
            luaX_next ls
        Case TK_IF
            ifstat ls, ln
        Case TK_WHILE
            whilestat ls, ln
        Case TK_DO
            luaX_next ls
            block ls
            check_match ls, TK_END, TK_DO, ln
        Case TK_FOR
            forstat ls, ln
        Case TK_REPEAT
            repeatstat ls, ln
        Case TK_FUNCTION
            funcstat ls, ln
        Case TK_LOCAL
            luaX_next ls
            If testnext(ls, TK_FUNCTION) Then
                localfunc ls
            Else
                localstat ls
            End If
        Case TK_DBCOLON
            luaX_next ls
            labelstat ls, str_checkname(ls), ln
        Case TK_RETURN
            luaX_next ls
            retstat ls
        Case TK_BREAK
            breakstat ls
        Case TK_GOTO
            luaX_next ls
            gotostat ls
        Case Else
            exprstat ls
    End Select
    MemPutByte fs + FS_FREEREG, luaY_nvarstack(fs) And &HFF
    leavelevel ls
End Sub

'--- entry points ---------------------------------------------------------------

' lparser.c:1923  static void mainfunc (LexState *ls, FuncState *fs)
Private Sub mainfunc(ByVal ls As Long, ByVal fs As Long)
    Dim bl As Long
    Dim env As Long
    bl = MemAllocZero(BL_SIZE)
    open_func ls, fs, bl
    setvararg fs, 0
    env = allocupvalue(fs)
    MemPutByte env + UVD_INSTACK, 1
    MemPutByte env + UVD_IDX, 0
    MemPutByte env + UVD_KIND, VDKREG
    MemPutLong env + UVD_NAME, MemGetLong(ls + LEX_ENVN)
    luaX_next ls
    statlist ls
    checkTok ls, TK_EOS
    close_func ls
    MemFree bl
End Sub

' lparser.c:1941  LClosure *luaY_parser (lua_State *L, ZIO *z, Mbuffer *buff,
'                                       Dyndata *dyd, const char *name,
'                                       int firstchar)
Public Function luaY_parser(ByVal L As Long, ByVal z As Long, ByVal buff As Long, _
                            ByVal dyd As Long, ByVal name As Long, _
                            ByVal firstchar As Long) As Long
    Dim ls As Long
    Dim fs As Long
    Dim cl As Long
    Dim f As Long
    Dim top As Long

    ls = MemAllocZero(LEX_SIZE)
    fs = MemAllocZero(FS_SIZE)
    cl = luaF_newLclosure(L, 1)
    top = MemGetLong(L + LS_TOP)
    setclLvalue2s L, top, cl
    luaD_inctop L

    MemPutLong ls + LEX_H, luaH_new(L)
    top = MemGetLong(L + LS_TOP)
    sethvalue2s L, top, MemGetLong(ls + LEX_H)
    luaD_inctop L

    f = luaF_newproto(L)
    MemPutLong fs + FS_F, f
    MemPutLong cl + LC_P, f
    MemPutLong f + P_SOURCE, luaS_new(L, name)
    MemPutLong ls + LEX_BUFF, buff
    MemPutLong ls + LEX_DYD, dyd
    MemPutLong dyd + DD_ACTVAR_N, 0
    MemPutLong dyd + DD_GT + LL_N, 0
    MemPutLong dyd + DD_LABEL + LL_N, 0

    luaX_setinput L, ls, z, MemGetLong(f + P_SOURCE), firstchar
    mainfunc ls, fs

    top = MemGetLong(L + LS_TOP) - SV_SIZE
    MemPutLong L + LS_TOP, top
    luaY_parser = cl

    MemFree fs
    MemFree ls
End Function
