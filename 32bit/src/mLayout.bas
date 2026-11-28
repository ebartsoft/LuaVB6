Attribute VB_Name = "mLayout"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Single source of truth for in-memory layouts.
'
' Model
' -----
' The port uses raw 32-bit process heap blocks addressed by VB6 Long values.
' Fields are read/written through the typed accessors in mPlatform, so the
' C structs become "pointer + field offset" rather than VB6 UDTs.
'
' The offsets below model a 32-bit MSVC build (/Zp8, Win32) of Lua 5.4.8:
'   lua_Number  = double   (8 bytes, 8-byte alignment)
'   lua_Integer = int      (4 bytes)
'   size_t      = 4 bytes
'   pointer     = 4 bytes
'
' Nothing outside this project depends on these offsets except the bytecode
' format, which only depends on the integer/instruction sizes (both 4 bytes).
' If an offset is ever changed, change it here and re-run the self-test.
'
' Every struct name/field name keeps the C spelling. The VB6 suffix _SIZE is
' the sizeof() value; other constants are byte offsets from the struct base.
'===============================================================================
Option Explicit

'--- basic scalar sizes ---------------------------------------------------------
Public Const SZ_BYTE As Long = 1
Public Const SZ_SHORT As Long = 2
Public Const SZ_INT As Long = 4
Public Const SZ_UINT As Long = 4
Public Const SZ_LONG As Long = 4
Public Const SZ_SIZE_T As Long = 4
Public Const SZ_PTR As Long = 4
Public Const SZ_NUMBER As Long = 8
Public Const SZ_INTEGER As Long = 4
Public Const SZ_INSTRUCTION As Long = 4
Public Const ALIGN_NUMBER As Long = 8

'--- pointer-ish aliases --------------------------------------------------------
Public Const NULLPTR As Long = 0

'--- TValue / Value -------------------------------------------------------------
' typedef union Value { GCObject *gc; void *p; lua_CFunction f;
'                       lua_Integer i; lua_Number n; lu_byte ub; } Value;
' The union occupies 8 bytes (double alignment).
Public Const TV_VALUE As Long = 0      ' union Value (or first 8 bytes of any member)
Public Const TV_TT As Long = 8         ' lu_byte tt_
Public Const TV_PAD As Long = 9
Public Const TV_SIZE As Long = 16
Public Const TV_ALIGN As Long = 8

'--- StackValue -----------------------------------------------------------------
' union { TValue val; struct { TValuefields; unsigned short delta; } tbclist; }
Public Const SV_VAL As Long = 0
Public Const SV_TBC_TT As Long = 8
Public Const SV_TBC_DELTA As Long = 10
Public Const SV_SIZE As Long = 16          ' TValue is 16, so the union is 16
Public Const SV_ALIGN As Long = 8

' s2v(o) is the address of the embedded TValue, which is at offset 0.
' (Kept as a function in mTValue.)

'--- CommonHeader / GCObject ----------------------------------------------------
Public Const GC_NEXT As Long = 0           ' struct GCObject *next
Public Const GC_TT As Long = 4             ' lu_byte tt
Public Const GC_MARKED As Long = 5         ' lu_byte marked
Public Const GC_SIZE As Long = 8
Public Const GC_ALIGN As Long = 4

'--- TString --------------------------------------------------------------------
Public Const TS_NEXT As Long = 0
Public Const TS_TT As Long = 4
Public Const TS_MARKED As Long = 5
Public Const TS_EXTRA As Long = 6
Public Const TS_SHRLEN As Long = 7
Public Const TS_HASH As Long = 8           ' unsigned int hash
Public Const TS_U As Long = 12             ' union { size_t lnglen; TString *hnext; }
Public Const TS_CONTENTS As Long = 16      ' char contents[1]
Public Const TS_SIZE As Long = 20          ' offsetof(TString, contents) + 1 char, rounded
Public Const TS_ALIGN As Long = 4
Public Const SHRLEN_LONG As Long = 255     ' 0xFF marks a long string in shrlen

'--- Udata ----------------------------------------------------------------------
Public Const UD_NEXT As Long = 0
Public Const UD_TT As Long = 4
Public Const UD_MARKED As Long = 5
Public Const UD_NUVALUE As Long = 8        ' unsigned short
Public Const UD_LEN As Long = 12           ' size_t
Public Const UD_METATABLE As Long = 16     ' Table *
Public Const UD_GCLIST As Long = 20        ' GCObject *
Public Const UD_UV As Long = 24            ' UValue uv[1]
Public Const UD_UV_SIZE As Long = 16       ' sizeof(UValue)
Public Const UD_UV_ALIGN As Long = 8
Public Const UD_SIZE As Long = 40          ' with uv[1]
Public Const UD_ALIGN As Long = 8
Public Const UD0_BINDATA As Long = 24      ' offsetof(Udata0, bindata)
Public Const UD0_SIZE As Long = 32         ' no user values

'--- Upvaldesc / LocVar / AbsLineInfo -------------------------------------------
Public Const UVD_NAME As Long = 0
Public Const UVD_INSTACK As Long = 4
Public Const UVD_IDX As Long = 5
Public Const UVD_KIND As Long = 6
Public Const UVD_SIZE As Long = 8

Public Const LV_VARNAME As Long = 0
Public Const LV_STARTPC As Long = 4
Public Const LV_ENDPC As Long = 8
Public Const LV_SIZE As Long = 12

Public Const ALI_PC As Long = 0
Public Const ALI_LINE As Long = 4
Public Const ALI_SIZE As Long = 8

'--- Proto ----------------------------------------------------------------------
Public Const P_NEXT As Long = 0
Public Const P_TT As Long = 4
Public Const P_MARKED As Long = 5
Public Const P_NUMPARAMS As Long = 6
Public Const P_IS_VARARG As Long = 7
Public Const P_MAXSTACKSIZE As Long = 8
Public Const P_SIZEUPVALUES As Long = 12
Public Const P_SIZEK As Long = 16
Public Const P_SIZECODE As Long = 20
Public Const P_SIZELINEINFO As Long = 24
Public Const P_SIZEP As Long = 28
Public Const P_SIZELOCVARS As Long = 32
Public Const P_SIZEAbslineinfo As Long = 36
Public Const P_LINEDEFINED As Long = 40
Public Const P_LASTLINEDEFINED As Long = 44
Public Const P_K As Long = 48
Public Const P_CODE As Long = 52
Public Const P_P As Long = 56
Public Const P_UPVALUES As Long = 60
Public Const P_LINEINFO As Long = 64
Public Const P_ABSLINEINFO As Long = 68
Public Const P_LOCVARS As Long = 72
Public Const P_SOURCE As Long = 76
Public Const P_GCLIST As Long = 80
Public Const P_SIZE As Long = 84
Public Const P_ALIGN As Long = 4

'--- CClosure / LClosure / Closure ----------------------------------------------
Public Const CC_NEXT As Long = 0
Public Const CC_TT As Long = 4
Public Const CC_MARKED As Long = 5
Public Const CC_NUPVALUES As Long = 6
Public Const CC_GCLIST As Long = 8
Public Const CC_F As Long = 12             ' lua_CFunction
Public Const CC_UPVALUE As Long = 16       ' TValue upvalue[1]
Public Const CC_SIZE As Long = 32
Public Const CC_ALIGN As Long = 8

Public Const LC_NEXT As Long = 0
Public Const LC_TT As Long = 4
Public Const LC_MARKED As Long = 5
Public Const LC_NUPVALUES As Long = 6
Public Const LC_GCLIST As Long = 8
Public Const LC_P As Long = 12             ' Proto *
Public Const LC_UPVALS As Long = 16        ' UpVal *upvals[1]
Public Const LC_SIZE As Long = 20
Public Const LC_ALIGN As Long = 4

'--- UpVal ----------------------------------------------------------------------
' union v { TValue *p; ptrdiff_t offset; } is 4 bytes at offset 8.
' union u { struct { UpVal *next; UpVal **previous; } open; TValue value; }
' is 16 bytes at offset 16 (8-byte alignment), so sizeof(UpVal) is 32.
Public Const UV_NEXT As Long = 0
Public Const UV_TT As Long = 4
Public Const UV_MARKED As Long = 5
Public Const UV_V As Long = 8
Public Const UV_U As Long = 16
Public Const UV_OPEN_NEXT As Long = 16
Public Const UV_OPEN_PREVIOUS As Long = 20
Public Const UV_VALUE As Long = 16
Public Const UV_SIZE As Long = 32
Public Const UV_ALIGN As Long = 8

'--- Table ----------------------------------------------------------------------
Public Const TB_NEXT As Long = 0
Public Const TB_TT As Long = 4
Public Const TB_MARKED As Long = 5
Public Const TB_FLAGS As Long = 6
Public Const TB_LSIZENODE As Long = 7
Public Const TB_ALIMIT As Long = 8         ' unsigned int
Public Const TB_ARRAY As Long = 12         ' TValue *
Public Const TB_NODE As Long = 16          ' Node *
Public Const TB_LASTFREE As Long = 20      ' Node *
Public Const TB_METATABLE As Long = 24
Public Const TB_GCLIST As Long = 28
Public Const TB_SIZE As Long = 32
Public Const TB_ALIGN As Long = 4

'--- Node -----------------------------------------------------------------------
' union Node { struct NodeKey { TValuefields; lu_byte key_tt; int next;
'                               Value key_val; } u; TValue i_val; }
' value_ at 0, tt_ at 8, key_tt at 9, next at 12, key_val at 16; size 24.
Public Const ND_VALUE As Long = 0
Public Const ND_TT As Long = 8
Public Const ND_KEYTT As Long = 9
Public Const ND_NEXT As Long = 12
Public Const ND_KEYVAL As Long = 16
Public Const ND_SIZE As Long = 24
Public Const ND_ALIGN As Long = 8

'--- stringtable ----------------------------------------------------------------
Public Const ST_HASH As Long = 0
Public Const ST_NUSE As Long = 4
Public Const ST_SIZE As Long = 8
Public Const ST_BYTES As Long = 12

'--- CallInfo -------------------------------------------------------------------
Public Const CI_FUNC As Long = 0
Public Const CI_TOP As Long = 4
Public Const CI_PREVIOUS As Long = 8
Public Const CI_NEXT As Long = 12
Public Const CI_U As Long = 16

Public Const CI_U_L_SAVEDPC As Long = 16
Public Const CI_U_L_TRAP As Long = 20
Public Const CI_U_L_NEXTRARGS As Long = 24

Public Const CI_U_C_K As Long = 16
Public Const CI_U_C_OLD_ERRFUNC As Long = 20
Public Const CI_U_C_CTX As Long = 24

Public Const CI_U2 As Long = 28
Public Const CI_U2_FUNCIDX As Long = 28
Public Const CI_U2_NYIELD As Long = 28
Public Const CI_U2_NRES As Long = 28
Public Const CI_U2_FTRANSFER As Long = 28
Public Const CI_U2_NTRANSFER As Long = 30

Public Const CI_NRESULTS As Long = 32
Public Const CI_CALLSTATUS As Long = 34
Public Const CI_SIZE As Long = 36
Public Const CI_ALIGN As Long = 4

' CallInfo status bits
Public Const CIST_OAH As Long = 1
Public Const CIST_C As Long = 2
Public Const CIST_FRESH As Long = 4
Public Const CIST_HOOKED As Long = 8
Public Const CIST_YPCALL As Long = 16
Public Const CIST_TAIL As Long = 32
Public Const CIST_HOOKYIELD As Long = 64
Public Const CIST_FIN As Long = 128
Public Const CIST_TRAN As Long = 256
Public Const CIST_CLSRET As Long = 512
Public Const CIST_LEQ As Long = 8192
Public Const CIST_RECST As Long = 10

'--- lua_State ------------------------------------------------------------------
Public Const LS_NEXT As Long = 0
Public Const LS_TT As Long = 4
Public Const LS_MARKED As Long = 5
Public Const LS_STATUS As Long = 6
Public Const LS_ALLOWHOOK As Long = 7
Public Const LS_NCI As Long = 8            ' unsigned short
Public Const LS_TOP As Long = 12
Public Const LS_G As Long = 16             ' global_State *
Public Const LS_CI As Long = 20            ' CallInfo *
Public Const LS_STACK_LAST As Long = 24
Public Const LS_STACK As Long = 28
Public Const LS_OPENUPVAL As Long = 32     ' UpVal *
Public Const LS_TBCLIST As Long = 36
Public Const LS_GCLIST As Long = 40
Public Const LS_TWUPS As Long = 44
Public Const LS_ERRORJMP As Long = 48      ' lua_longjmp *
Public Const LS_BASE_CI As Long = 52       ' CallInfo base_ci
Public Const LS_HOOK As Long = 88          ' lua_Hook
Public Const LS_ERRFUNC As Long = 92
Public Const LS_NCCALLS As Long = 96       ' l_uint32
Public Const LS_OLDPC As Long = 100
Public Const LS_BASEHOOKCOUNT As Long = 104
Public Const LS_HOOKCOUNT As Long = 108
Public Const LS_HOOKMASK As Long = 112
Public Const LS_SIZE As Long = 116
Public Const LS_ALIGN As Long = 4

'--- global_State ---------------------------------------------------------------
Public Const GS_FREALLOC As Long = 0       ' lua_Alloc
Public Const GS_UD As Long = 4
Public Const GS_TOTALBYTES As Long = 8     ' l_mem
Public Const GS_GCDEBT As Long = 12        ' l_mem
Public Const GS_GCESTIMATE As Long = 16    ' lu_mem
Public Const GS_LASTATOMIC As Long = 20    ' lu_mem
Public Const GS_STRT As Long = 24          ' stringtable
Public Const GS_STRT_HASH As Long = 24
Public Const GS_STRT_NUSE As Long = 28
Public Const GS_STRT_SIZE As Long = 32
Public Const GS_L_REGISTRY As Long = 40    ' TValue
Public Const GS_NILVALUE As Long = 56      ' TValue
Public Const GS_SEED As Long = 72
Public Const GS_CURRENTWHITE As Long = 76
Public Const GS_GCSTATE As Long = 77
Public Const GS_GCKIND As Long = 78
Public Const GS_GCSTOPEM As Long = 79
Public Const GS_GENMINORMUL As Long = 80
Public Const GS_GENMAJORMUL As Long = 81
Public Const GS_GCSTP As Long = 82
Public Const GS_GCEMERGENCY As Long = 83
Public Const GS_GCPAUSE As Long = 84
Public Const GS_GCSTEPMUL As Long = 85
Public Const GS_GCSTEPSIZE As Long = 86
Public Const GS_ALLGC As Long = 88
Public Const GS_SWEEPGC As Long = 92
Public Const GS_FINOBJ As Long = 96
Public Const GS_GRAY As Long = 100
Public Const GS_GRAYAGAIN As Long = 104
Public Const GS_WEAK As Long = 108
Public Const GS_EPHEMERON As Long = 112
Public Const GS_ALLWEAK As Long = 116
Public Const GS_TOBEFNZ As Long = 120
Public Const GS_FIXEDGC As Long = 124
Public Const GS_SURVIVAL As Long = 128
Public Const GS_OLD1 As Long = 132
Public Const GS_REALLYOLD As Long = 136
Public Const GS_FIRSTOLD1 As Long = 140
Public Const GS_FINOBJSUR As Long = 144
Public Const GS_FINOBJOLD1 As Long = 148
Public Const GS_FINOBJROLD As Long = 152
Public Const GS_TWUPS As Long = 156
Public Const GS_PANIC As Long = 160
Public Const GS_MAINTHREAD As Long = 164
Public Const GS_MEMERRMSG As Long = 168
Public Const GS_TMNAME As Long = 172       ' TString *tmname[TM_N]
Public Const GS_MT As Long = 272           ' Table *mt[LUA_NUMTYPES]
Public Const GS_STRCACHE As Long = 308     ' TString *strcache[STRCACHE_N][STRCACHE_M]
Public Const GS_WARNF As Long = 732
Public Const GS_UD_WARN As Long = 736
Public Const GS_SIZE As Long = 744
Public Const GS_ALIGN As Long = 8

' Tag methods (ltm.h, ORDER TM) and number of basic types (LUA_NUMTYPES)
Public Const TM_INDEX As Long = 0
Public Const TM_NEWINDEX As Long = 1
Public Const TM_GC As Long = 2
Public Const TM_MODE As Long = 3
Public Const TM_LEN As Long = 4
Public Const TM_EQ As Long = 5      ' last tag method with fast access
Public Const TM_ADD As Long = 6
Public Const TM_SUB As Long = 7
Public Const TM_MUL As Long = 8
Public Const TM_MOD As Long = 9
Public Const TM_POW As Long = 10
Public Const TM_DIV As Long = 11
Public Const TM_IDIV As Long = 12
Public Const TM_BAND As Long = 13
Public Const TM_BOR As Long = 14
Public Const TM_BXOR As Long = 15
Public Const TM_SHL As Long = 16
Public Const TM_SHR As Long = 17
Public Const TM_UNM As Long = 18
Public Const TM_BNOT As Long = 19
Public Const TM_LT As Long = 20
Public Const TM_LE As Long = 21
Public Const TM_CONCAT As Long = 22
Public Const TM_CALL As Long = 23
Public Const TM_CLOSE As Long = 24
Public Const TM_N As Long = 25
Public Const GS_TMNAME_ENTRY As Long = 4
Public Const GS_MT_ENTRY As Long = 4
Public Const GS_STRCACHE_ENTRY As Long = 4
Public Const GS_STRCACHE_STRIDE As Long = STRCACHE_M * GS_STRCACHE_ENTRY

'--- LX / LG --------------------------------------------------------------------
Public Const LX_EXTRA As Long = 0          ' lu_byte extra_[LUA_EXTRASPACE]
Public Const LX_L As Long = 4              ' lua_State l
Public Const LX_SIZE As Long = 120         ' LUA_EXTRASPACE + sizeof(lua_State)
Public Const LG_L As Long = 0              ' LX l
Public Const LG_G As Long = 120            ' global_State g
Public Const LG_SIZE As Long = 864

'--- lua_longjmp (ldo.c) --------------------------------------------------------
' struct lua_longjmp {
'   struct lua_longjmp *previous;
'   luai_jmpbuf b;            (Win32 MSVC jmp_buf = int[16] = 64 bytes)
'   volatile int status;
' };
' The port emulates longjmp with On Error / Err.Raise, so 'b' is allocated but
' never used; keeping the C layout makes the structure self-documenting.
Public Const LJ_PREVIOUS As Long = 0
Public Const LJ_B As Long = 4
Public Const LJ_STATUS As Long = 68
Public Const LJ_SIZE As Long = 72

'--- ZIO / Mbuffer --------------------------------------------------------------
Public Const Z_N As Long = 0               ' size_t
Public Const Z_P As Long = 4               ' const char *
Public Const Z_READER As Long = 8          ' lua_Reader
Public Const Z_DATA As Long = 12           ' void *
Public Const Z_L As Long = 16              ' lua_State *
Public Const Z_SIZE As Long = 20

Public Const MB_BUFFER As Long = 0
Public Const MB_N As Long = 4
Public Const MB_BUFFSIZE As Long = 8
Public Const MB_SIZE As Long = 12

'--- luaL_Buffer / luaL_Reg / luaL_Stream ---------------------------------------
Public Const LB_B As Long = 0
Public Const LB_SIZE As Long = 4
Public Const LB_N As Long = 8
Public Const LB_L As Long = 12
Public Const LB_INIT As Long = 16
Public Const LB_INIT_SIZE As Long = 512    ' LUAL_BUFFERSIZE
Public Const LB_TOTAL_SIZE As Long = 528
Public Const LB_ALIGN As Long = 8

Public Const LR_NAME As Long = 0
Public Const LR_FUNC As Long = 4
Public Const LR_SIZE As Long = 8

Public Const LST_F As Long = 0
Public Const LST_CLOSEF As Long = 4
Public Const LST_SIZE As Long = 8

'--- lua_Debug ------------------------------------------------------------------
Public Const DB_EVENT As Long = 0
Public Const DB_NAME As Long = 4
Public Const DB_NAMEWHAT As Long = 8
Public Const DB_WHAT As Long = 12
Public Const DB_SOURCE As Long = 16
Public Const DB_SRCLEN As Long = 20
Public Const DB_CURRENTLINE As Long = 24
Public Const DB_LINEDEFINED As Long = 28
Public Const DB_LASTLINEDEFINED As Long = 32
Public Const DB_NUPS As Long = 36
Public Const DB_NPARAMS As Long = 37
Public Const DB_ISVARARG As Long = 38
Public Const DB_ISTAILCALL As Long = 39
Public Const DB_FTRANSFER As Long = 40
Public Const DB_NTRANSFER As Long = 42
Public Const DB_SHORT_SRC As Long = 44      ' char short_src[LUA_IDSIZE]
Public Const DB_I_CI As Long = 104
Public Const DB_SIZE As Long = 108

'--- lexer / parser structures --------------------------------------------------
Public Const SEM_R As Long = 0             ' lua_Number
Public Const SEM_I As Long = 0             ' lua_Integer
Public Const SEM_TS As Long = 0            ' TString *
Public Const SEM_SIZE As Long = 8

Public Const TK_TOKEN As Long = 0
Public Const TK_SEMINFO As Long = 8
Public Const TK_SIZE As Long = 16

Public Const LEX_CURRENT As Long = 0
Public Const LEX_LINENUMBER As Long = 4
Public Const LEX_LASTLINE As Long = 8
Public Const LEX_T As Long = 16
Public Const LEX_LOOKAHEAD As Long = 32
Public Const LEX_FS As Long = 48
Public Const LEX_L As Long = 52
Public Const LEX_Z As Long = 56
Public Const LEX_BUFF As Long = 60
Public Const LEX_H As Long = 64
Public Const LEX_DYD As Long = 68
Public Const LEX_SOURCE As Long = 72
Public Const LEX_ENVN As Long = 76
Public Const LEX_SIZE As Long = 80

Public Const EXP_K As Long = 0
Public Const EXP_U As Long = 8
Public Const EXP_U_IVAL As Long = 8
Public Const EXP_U_NVAL As Long = 8
Public Const EXP_U_STRVAL As Long = 8
Public Const EXP_U_INFO As Long = 8
Public Const EXP_U_IND_IDX As Long = 8
Public Const EXP_U_IND_T As Long = 10
Public Const EXP_U_VAR_RIDX As Long = 8
Public Const EXP_U_VAR_VIDX As Long = 10
Public Const EXP_T As Long = 16
Public Const EXP_F As Long = 20
Public Const EXP_SIZE As Long = 24

Public Const VD_K As Long = 0
Public Const VD_VALUE As Long = 0
Public Const VD_TT As Long = 8
Public Const VD_KIND As Long = 9
Public Const VD_RIDX As Long = 10
Public Const VD_PIDX As Long = 12
Public Const VD_NAME As Long = 16
Public Const VD_SIZE As Long = 24

Public Const LD_NAME As Long = 0
Public Const LD_PC As Long = 4
Public Const LD_LINE As Long = 8
Public Const LD_NACTVAR As Long = 12
Public Const LD_CLOSE As Long = 13
Public Const LD_SIZE As Long = 16

Public Const LL_ARR As Long = 0
Public Const LL_N As Long = 4
Public Const LL_SIZE As Long = 8
Public Const LL_BYTES As Long = 12

Public Const DD_ACTVAR_ARR As Long = 0
Public Const DD_ACTVAR_N As Long = 4
Public Const DD_ACTVAR_SIZE As Long = 8
Public Const DD_GT As Long = 12
Public Const DD_LABEL As Long = 24
Public Const DD_SIZE As Long = 36

Public Const FS_F As Long = 0
Public Const FS_PREV As Long = 4
Public Const FS_LS As Long = 8
Public Const FS_BL As Long = 12
Public Const FS_PC As Long = 16
Public Const FS_LASTTARGET As Long = 20
Public Const FS_PREVIOUSLINE As Long = 24
Public Const FS_NK As Long = 28
Public Const FS_NP As Long = 32
Public Const FS_NABSLINEINFO As Long = 36
Public Const FS_FIRSTLOCAL As Long = 40
Public Const FS_FIRSTLABEL As Long = 44
Public Const FS_NDEBUGVARS As Long = 48
Public Const FS_NACTVAR As Long = 50
Public Const FS_NUPS As Long = 51
Public Const FS_FREEREG As Long = 52
Public Const FS_IWTHABS As Long = 53
Public Const FS_NEEDCLOSE As Long = 54
Public Const FS_SIZE As Long = 56

Public Const BL_PREVIOUS As Long = 0
Public Const BL_FIRSTLABEL As Long = 4
Public Const BL_FIRSTGOTO As Long = 8
Public Const BL_NACTVAR As Long = 12
Public Const BL_UPVAL As Long = 13
Public Const BL_ISLOOP As Long = 14
Public Const BL_INSIDETBC As Long = 15
Public Const BL_SIZE As Long = 16

'--- tag construction -----------------------------------------------------------
Public Const BIT_ISCOLLECTABLE As Long = 64

' Tag values. These equal the C LUA_V* macros.
Public Const LUA_VNIL As Long = 0
Public Const LUA_VEMPTY As Long = 16
Public Const LUA_VABSTKEY As Long = 32

Public Const LUA_VFALSE As Long = 1
Public Const LUA_VTRUE As Long = 17

Public Const LUA_VNUMINT As Long = 3
Public Const LUA_VNUMFLT As Long = 19

Public Const LUA_VSHRSTR As Long = 4
Public Const LUA_VLNGSTR As Long = 20

Public Const LUA_VTHREAD As Long = 8

Public Const LUA_VLIGHTUSERDATA As Long = 2
Public Const LUA_VUSERDATA As Long = 7

Public Const LUA_VLCL As Long = 6
Public Const LUA_VLCF As Long = 22
Public Const LUA_VCCL As Long = 38
Public Const LUA_VLVBF As Long = 54
' The C tree comments out LUA_VVBCL; keep the name for the dead macros.
Public Const LUA_VVBCL As Long = 54

Public Const LUA_VUPVAL As Long = 9
Public Const LUA_VPROTO As Long = 10
Public Const LUA_VTABLE As Long = 5

' makevariant(t,v) = (t) | ((v) << 4). VB6 Shl on a Long is a 32-bit shift.
Public Function makevariant(ByVal t As Long, ByVal v As Long) As Long
    makevariant = t Or (v * 16)
End Function

Public Function ctb(ByVal t As Long) As Long
    ctb = t Or BIT_ISCOLLECTABLE
End Function

Public Function lua_makevariant(ByVal t As Long, ByVal v As Long) As Long
    lua_makevariant = t Or (v * 16)
End Function

' Compile-time assertions implemented as a startup check.
Public Function LayoutSelfCheck(ByRef failures As Long) As Boolean
    Dim ok As Boolean
    ok = True

    If TV_SIZE <> 16 Then ok = False
    If TV_TT <> 8 Then ok = False
    If TS_CONTENTS <> 16 Then ok = False
    If UD_UV <> 24 Then ok = False
    If UV_U <> 16 Then ok = False
    If ND_SIZE <> 24 Then ok = False
    If CI_SIZE <> 36 Then ok = False
    If LS_BASE_CI <> 52 Then ok = False
    If LS_SIZE <> 116 Then ok = False
    If LX_SIZE <> 120 Then ok = False
    If GS_SIZE <> 744 Then ok = False
    If LG_G <> 120 Then ok = False
    If LG_SIZE <> 864 Then ok = False
    If LJ_PREVIOUS <> 0 Then ok = False
    If LJ_B <> 4 Then ok = False
    If LJ_STATUS <> 68 Then ok = False
    If LJ_SIZE <> 72 Then ok = False
    If LB_TOTAL_SIZE <> 528 Then ok = False
    If DB_SIZE <> 108 Then ok = False

    If Not ok Then failures = failures + 1
    LayoutSelfCheck = ok
End Function
