Attribute VB_Name = "mLex"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\llex.c (511 lines)
' Header : llex.h
' Role   : Lexer (tokens, numbers, strings, long brackets)
' Status : COMPLETE (verified by TestLex)
'
' Do not rename this module: the translation ledger and the porting guide
' reference it by this name. Keep the C function names (VB6 is case-insensitive).
'
' Function checklist (source line, C name):
'   [x]    57  save
'   [x]    70  luaX_init
'   [x]    82  luaX_token2str
'   [x]    99  txtToken
'   [x]   111  lexerror
'   [x]   119  luaX_syntaxerror
'   [x]   134  luaX_newstring
'   [x]   156  inclinenumber
'   [x]   167  luaX_setinput
'   [x]   191  check_next1
'   [x]   204  check_next2
'   [x]   227  read_numeral
'   [x]   265  skip_sep
'   [x]   280  read_long_string
'   [x]   319  esccheck
'   [x]   328  gethexa
'   [x]   335  readhexaesc
'   [x]   343  readutf8esc
'   [x]   361  utf8esc
'   [x]   369  readdecesc
'   [x]   382  read_string
'   [x]   445  llex
'   [x]   565  luaX_next
'   [x]   576  luaX_lookahead
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'===============================================================================
Option Explicit

'--- token codes (llex.h enum RESERVED) ------------------------------------------
Public Const FIRST_RESERVED As Long = 256
Public Const TK_AND As Long = 256
Public Const TK_BREAK As Long = 257
Public Const TK_DO As Long = 258
Public Const TK_ELSE As Long = 259
Public Const TK_ELSEIF As Long = 260
Public Const TK_END As Long = 261
Public Const TK_FALSE As Long = 262
Public Const TK_FOR As Long = 263
Public Const TK_FUNCTION As Long = 264
Public Const TK_GOTO As Long = 265
Public Const TK_IF As Long = 266
Public Const TK_IN As Long = 267
Public Const TK_LOCAL As Long = 268
Public Const TK_NIL As Long = 269
Public Const TK_NOT As Long = 270
Public Const TK_OR As Long = 271
Public Const TK_REPEAT As Long = 272
Public Const TK_RETURN As Long = 273
Public Const TK_THEN As Long = 274
Public Const TK_TRUE As Long = 275
Public Const TK_UNTIL As Long = 276
Public Const TK_WHILE As Long = 277
Public Const TK_IDIV As Long = 278
Public Const TK_CONCAT As Long = 279
Public Const TK_DOTS As Long = 280
Public Const TK_EQ As Long = 281
Public Const TK_GE As Long = 282
Public Const TK_LE As Long = 283
Public Const TK_NE As Long = 284
Public Const TK_SHL As Long = 285
Public Const TK_SHR As Long = 286
Public Const TK_DBCOLON As Long = 287
Public Const TK_EOS As Long = 288
Public Const TK_FLT As Long = 289
Public Const TK_INT As Long = 290
Public Const TK_NAME As Long = 291
Public Const TK_STRING As Long = 292
Public Const NUM_RESERVED As Long = 22
Public Const LUA_MINBUFFER As Long = 32

' Stable ANSI pointers for the token spellings (luaX_tokens).
Private mTokenPtrs(0 To 36) As Long
Private mTokenPtrsInit As Boolean

' (translation starts here)

'--- lexer initialization ------------------------------------------------------

' llex.c:70  void luaX_init (lua_State *L)
' Creates the "_ENV" name and marks each reserved word as reserved through
' TString.extra. The token strings below are the first NUM_RESERVED entries of
' luaX_tokens (llex.c), in the same order as the TK_* enum.
Public Sub luaX_init(ByVal L As Long)
    Dim reserved(0 To 21) As String
    Dim i As Long
    Dim p As Long
    Dim ts As Long
    Dim e As Long

    reserved(0) = "and"
    reserved(1) = "break"
    reserved(2) = "do"
    reserved(3) = "else"
    reserved(4) = "elseif"
    reserved(5) = "end"
    reserved(6) = "false"
    reserved(7) = "for"
    reserved(8) = "function"
    reserved(9) = "goto"
    reserved(10) = "if"
    reserved(11) = "in"
    reserved(12) = "local"
    reserved(13) = "nil"
    reserved(14) = "not"
    reserved(15) = "or"
    reserved(16) = "repeat"
    reserved(17) = "return"
    reserved(18) = "then"
    reserved(19) = "true"
    reserved(20) = "until"
    reserved(21) = "while"

    e = luaS_newliteral(L, "_ENV")            ' create env name
    luaC_fix L, e                             ' never collect this name

    For i = 0 To 21
        p = AllocCStringA(reserved(i))
        ts = luaS_new(L, p)
        MemFree p
        luaC_fix L, ts                        ' reserved words are permanent
        MemPutByte ts + TS_EXTRA, i + 1       ' reserved word
    Next i
End Sub

'--- lexical errors -------------------------------------------------------------

' llex.c:57  static void save (LexState *ls, int c)
Private Sub save(ByVal ls As Long, ByVal c As Long)
    Dim b As Long
    Dim n As Long
    b = MemGetLong(ls + LEX_BUFF)
    n = MemGetLong(b + MB_N)
    If n + 1 > MemGetLong(b + MB_BUFFSIZE) Then
        If MemGetLong(b + MB_BUFFSIZE) >= MAX_SIZE \ 2 Then
            lexerror ls, "lexical element too long", 0
        End If
        luaZ_resizebuffer MemGetLong(ls + LEX_L), b, MemGetLong(b + MB_BUFFSIZE) * 2
    End If
    MemPutByte MemGetLong(b + MB_BUFFER) + n, c And &HFF
    MemPutLong b + MB_N, n + 1
End Sub

Private Function luaX_tokenPtr(ByVal idx As Long) As Long
    Dim names(0 To 36) As String
    Dim i As Long
    If Not mTokenPtrsInit Then
        names(0) = "and": names(1) = "break": names(2) = "do"
        names(3) = "else": names(4) = "elseif": names(5) = "end"
        names(6) = "false": names(7) = "for": names(8) = "function"
        names(9) = "goto": names(10) = "if": names(11) = "in"
        names(12) = "local": names(13) = "nil": names(14) = "not"
        names(15) = "or": names(16) = "repeat": names(17) = "return"
        names(18) = "then": names(19) = "true": names(20) = "until"
        names(21) = "while": names(22) = "//": names(23) = ".."
        names(24) = "...": names(25) = "==": names(26) = ">="
        names(27) = "<=": names(28) = "~=": names(29) = "<<"
        names(30) = ">>": names(31) = "::": names(32) = "<eof>"
        names(33) = "<number>": names(34) = "<integer>"
        names(35) = "<name>": names(36) = "<string>"
        For i = 0 To 36
            mTokenPtrs(i) = AllocCStringA(names(i))
        Next i
        mTokenPtrsInit = True
    End If
    luaX_tokenPtr = mTokenPtrs(idx)
End Function

' llex.c:82  const char *luaX_token2str (LexState *ls, int token)
Public Function luaX_token2str(ByVal ls As Long, ByVal token As Long) As Long
    Dim L As Long
    L = MemGetLong(ls + LEX_L)
    If token < FIRST_RESERVED Then             ' single-byte symbols?
        If lisprint(token) Then
            luaX_token2str = luaO_pushfstring1(L, "'%c'", token)
        Else                                   ' control character
            luaX_token2str = luaO_pushfstring1(L, "'<\%d>'", token)
        End If
    ElseIf token < TK_EOS Then                 ' fixed format?
        luaX_token2str = luaO_pushfstring1(L, "'%s'", CStringA(luaX_tokenPtr(token - FIRST_RESERVED)))
    Else                                        ' names, strings, numerals
        luaX_token2str = luaX_tokenPtr(token - FIRST_RESERVED)
    End If
End Function

' llex.c:99  static const char *txtToken (LexState *ls, int token)
Private Function txtToken(ByVal ls As Long, ByVal token As Long) As Long
    Select Case token
        Case TK_NAME, TK_STRING, TK_FLT, TK_INT
            save ls, 0
            txtToken = luaO_pushfstring1(MemGetLong(ls + LEX_L), "'%s'", _
                        CStringA(luaZ_buffer(MemGetLong(ls + LEX_BUFF))))
        Case Else
            txtToken = luaX_token2str(ls, token)
    End Select
End Function

' llex.c:111  static l_noret lexerror (LexState *ls, const char *msg, int token)
Private Sub lexerror(ByVal ls As Long, ByVal msg As String, ByVal token As Long)
    Dim L As Long
    Dim msgPtr As Long
    Dim full As String
    Dim tokstr As String
    L = MemGetLong(ls + LEX_L)
    msgPtr = AllocCStringA(msg)
    full = CStringA(luaG_addinfo(L, msgPtr, MemGetLong(ls + LEX_SOURCE), _
                                 MemGetLong(ls + LEX_LINENUMBER)))
    MemFree msgPtr
    If token <> 0 Then
        tokstr = CStringA(txtToken(ls, token))
        luaO_pushfstring2 L, "%s near %s", full, tokstr
    End If
    luaD_throw L, LUA_ERRSYNTAX
End Sub

' llex.c:119  l_noret luaX_syntaxerror (LexState *ls, const char *msg)
Public Sub luaX_syntaxerror(ByVal ls As Long, ByVal msg As String)
    lexerror ls, msg, MemGetLong(ls + LEX_T)
End Sub

'--- character stream helpers ---------------------------------------------------

' #define next(ls) (ls->current = zgetc(ls->z))
Private Sub nextChar(ByVal ls As Long)
    MemPutLong ls + LEX_CURRENT, zgetc(MemGetLong(ls + LEX_Z))
End Sub

' #define currIsNewline(ls) (ls->current == '\n' || ls->current == '\r')
Private Function currIsNewline(ByVal ls As Long) As Boolean
    Dim c As Long
    c = MemGetLong(ls + LEX_CURRENT)
    currIsNewline = (c = 10 Or c = 13)
End Function

' #define save_and_next(ls) (save(ls, ls->current), next(ls))
Private Sub saveAndNext(ByVal ls As Long)
    save ls, MemGetLong(ls + LEX_CURRENT)
    nextChar ls
End Sub

' llex.c:134  TString *luaX_newstring (LexState *ls, const char *str, size_t l)
Public Function luaX_newstring(ByVal ls As Long, ByVal str As Long, ByVal slen As Long) As Long
    Dim L As Long
    Dim ts As Long
    Dim o As Long
    Dim stv As Long

    L = MemGetLong(ls + LEX_L)
    ts = luaS_newlstr(L, str, slen)              ' create new string
    o = luaH_getstr(MemGetLong(ls + LEX_H), ts)
    If Not ttisnil(o) Then                       ' string already present?
        ts = MemGetLong(o + ND_KEYVAL)           ' get saved copy
    Else                                         ' not in use yet
        stv = MemGetLong(L + LS_TOP)             ' reserve stack space
        MemPutLong L + LS_TOP, stv + SV_SIZE
        setsvalue L, stv, ts                     ' temporarily anchor the string
        luaH_finishset L, MemGetLong(ls + LEX_H), stv, o, stv
        luaC_checkGC L
        MemPutLong L + LS_TOP, MemGetLong(L + LS_TOP) - SV_SIZE
    End If
    luaX_newstring = ts
End Function

' llex.c:156  static void inclinenumber (LexState *ls)
Private Sub inclinenumber(ByVal ls As Long)
    Dim old As Long
    old = MemGetLong(ls + LEX_CURRENT)
    nextChar ls                                  ' skip '\n' or '\r'
    If currIsNewline(ls) And MemGetLong(ls + LEX_CURRENT) <> old Then
        nextChar ls                              ' skip '\n\r' or '\r\n'
    End If
    MemPutLong ls + LEX_LINENUMBER, MemGetLong(ls + LEX_LINENUMBER) + 1
    If MemGetLong(ls + LEX_LINENUMBER) >= MAX_INT Then
        lexerror ls, "chunk has too many lines", 0
    End If
End Sub

' llex.c:167  void luaX_setinput (lua_State *L, LexState *ls, ZIO *z,
'                                 TString *source, int firstchar)
Public Sub luaX_setinput(ByVal L As Long, ByVal ls As Long, ByVal z As Long, _
                         ByVal source As Long, ByVal firstchar As Long)
    MemPutLong ls + LEX_T, 0
    MemPutLong ls + LEX_L, L
    MemPutLong ls + LEX_CURRENT, firstchar
    MemPutLong ls + LEX_LOOKAHEAD, TK_EOS        ' no look-ahead token
    MemPutLong ls + LEX_Z, z
    MemPutLong ls + LEX_FS, 0
    MemPutLong ls + LEX_LINENUMBER, 1
    MemPutLong ls + LEX_LASTLINE, 1
    MemPutLong ls + LEX_SOURCE, source
    MemPutLong ls + LEX_ENVN, luaS_newliteral(L, "_ENV")
    luaZ_resizebuffer L, MemGetLong(ls + LEX_BUFF), LUA_MINBUFFER
End Sub

'--- lexical analyzer -----------------------------------------------------------

' llex.c:191  static int check_next1 (LexState *ls, int c)
Private Function check_next1(ByVal ls As Long, ByVal c As Long) As Boolean
    If MemGetLong(ls + LEX_CURRENT) = c Then
        nextChar ls
        check_next1 = True
    End If
End Function

' llex.c:204  static int check_next2 (LexState *ls, const char *set)
Private Function check_next2(ByVal ls As Long, ByVal set_ As String) As Boolean
    Dim cur As Long
    cur = MemGetLong(ls + LEX_CURRENT)
    If cur = Asc(Mid$(set_, 1, 1)) Or cur = Asc(Mid$(set_, 2, 1)) Then
        saveAndNext ls
        check_next2 = True
    End If
End Function

' llex.c:227  static int read_numeral (LexState *ls, SemInfo *seminfo)
Private Function read_numeral(ByVal ls As Long, ByVal seminfo As Long) As Long
    Dim obj(0 To TV_SIZE - 1) As Byte
    Dim expo As String
    Dim first As Long

    first = MemGetLong(ls + LEX_CURRENT)
    saveAndNext ls
    expo = "Ee"
    If first = Asc("0") Then
        If check_next2(ls, "xX") Then expo = "Pp"
    End If
    Do
        If check_next2(ls, expo) Then            ' exponent mark?
            check_next2 ls, "-+"                 ' optional exponent sign
        ElseIf lisxdigit(MemGetLong(ls + LEX_CURRENT)) Or _
               MemGetLong(ls + LEX_CURRENT) = Asc(".") Then
            saveAndNext ls
        Else
            Exit Do
        End If
    Loop
    If lislalpha(MemGetLong(ls + LEX_CURRENT)) Then
        saveAndNext ls                           ' force an error
    End If
    save ls, 0
    If luaO_str2num(luaZ_buffer(MemGetLong(ls + LEX_BUFF)), VarPtr(obj(0))) = 0 Then
        lexerror ls, "malformed number", TK_FLT
    End If
    If ttisinteger(VarPtr(obj(0))) Then
        MemPutLong seminfo, I64Lo(ivalue64(VarPtr(obj(0))))
        MemPutLong seminfo + 4, I64Hi(ivalue64(VarPtr(obj(0))))
        read_numeral = TK_INT
    Else
        MemPutDouble seminfo, fltvalue(VarPtr(obj(0)))
        read_numeral = TK_FLT
    End If
End Function

' llex.c:265  static size_t skip_sep (LexState *ls)
Private Function skip_sep(ByVal ls As Long) As Long
    Dim count As Long
    Dim s As Long
    count = 0
    s = MemGetLong(ls + LEX_CURRENT)
    saveAndNext ls
    Do While MemGetLong(ls + LEX_CURRENT) = Asc("=")
        saveAndNext ls
        count = count + 1
    Loop
    If MemGetLong(ls + LEX_CURRENT) = s Then
        skip_sep = count + 2
    ElseIf count = 0 Then
        skip_sep = 1
    Else
        skip_sep = 0
    End If
End Function

' llex.c:280  static void read_long_string (LexState *ls, SemInfo *seminfo,
'                                           size_t sep)
Private Sub read_long_string(ByVal ls As Long, ByVal seminfo As Long, ByVal sep As Long)
    Dim line As Long
    Dim what As String
    Dim msg As Long

    line = MemGetLong(ls + LEX_LINENUMBER)       ' initial line
    saveAndNext ls                               ' skip 2nd '['
    If currIsNewline(ls) Then inclinenumber ls
    Do
        Select Case MemGetLong(ls + LEX_CURRENT)
            Case EOZ
                If seminfo <> 0 Then what = "string" Else what = "comment"
                msg = luaO_pushfstring2(MemGetLong(ls + LEX_L), _
                        "unfinished long %s (starting at line %d)", what, line)
                lexerror ls, CStringA(msg), TK_EOS
            Case Asc("]")
                If skip_sep(ls) = sep Then
                    saveAndNext ls               ' skip 2nd ']'
                    Exit Do
                End If
            Case 10, 13
                save ls, 10
                inclinenumber ls
                If seminfo = 0 Then
                    luaZ_resetbuffer MemGetLong(ls + LEX_BUFF)
                End If
            Case Else
                If seminfo <> 0 Then
                    saveAndNext ls
                Else
                    nextChar ls
                End If
        End Select
    Loop
    If seminfo <> 0 Then
        MemPutLong seminfo, luaX_newstring(ls, _
            luaZ_buffer(MemGetLong(ls + LEX_BUFF)) + sep, _
            luaZ_bufflen(MemGetLong(ls + LEX_BUFF)) - 2 * sep)
    End If
End Sub

' llex.c:319  static void esccheck (LexState *ls, int c, const char *msg)
Private Sub esccheck(ByVal ls As Long, ByVal c As Boolean, ByVal msg As String)
    If Not c Then
        If MemGetLong(ls + LEX_CURRENT) <> EOZ Then
            saveAndNext ls                       ' add current to the buffer
        End If
        lexerror ls, msg, TK_STRING
    End If
End Sub

' llex.c:328  static int gethexa (LexState *ls)
Private Function gethexa(ByVal ls As Long) As Long
    saveAndNext ls
    esccheck ls, lisxdigit(MemGetLong(ls + LEX_CURRENT)), _
              "hexadecimal digit expected"
    gethexa = luaO_hexavalue(MemGetLong(ls + LEX_CURRENT))
End Function

' llex.c:335  static int readhexaesc (LexState *ls)
Private Function readhexaesc(ByVal ls As Long) As Long
    Dim r As Long
    r = gethexa(ls)
    r = U32Shl(r, 4) + gethexa(ls)
    luaZ_buffremove MemGetLong(ls + LEX_BUFF), 2
    readhexaesc = r
End Function

' llex.c:343  static unsigned long readutf8esc (LexState *ls)
Private Function readutf8esc(ByVal ls As Long) As Long
    Dim r As Long
    Dim i As Long

    i = 4                                        ' '\', 'u', '{', first digit
    saveAndNext ls                               ' skip 'u'
    esccheck ls, (MemGetLong(ls + LEX_CURRENT) = Asc("{")), "missing '{'"
    r = gethexa(ls)                              ' at least one digit
    Do
        saveAndNext ls
        If Not lisxdigit(MemGetLong(ls + LEX_CURRENT)) Then Exit Do
        i = i + 1
        esccheck ls, (r <= &H7FFFFFF), "UTF-8 value too large"
        r = U32Shl(r, 4) + luaO_hexavalue(MemGetLong(ls + LEX_CURRENT))
    Loop
    esccheck ls, (MemGetLong(ls + LEX_CURRENT) = Asc("}")), "missing '}'"
    nextChar ls                                  ' skip '}'
    luaZ_buffremove MemGetLong(ls + LEX_BUFF), i
    readutf8esc = r
End Function

' llex.c:361  static void utf8esc (LexState *ls)
Private Sub utf8esc(ByVal ls As Long)
    Dim buff(0 To UTF8BUFFSZ - 1) As Byte
    Dim n As Long
    Dim r As Long

    r = readutf8esc(ls)
    n = luaO_utf8esc(VarPtr(buff(0)), r)
    Do While n > 0
        save ls, MemGetByte(VarPtr(buff(0)) + UTF8BUFFSZ - n)
        n = n - 1
    Loop
End Sub

' llex.c:369  static int readdecesc (LexState *ls)
Private Function readdecesc(ByVal ls As Long) As Long
    Dim i As Long
    Dim r As Long

    r = 0
    i = 0
    Do While i < 3 And lisdigit(MemGetLong(ls + LEX_CURRENT))
        r = 10 * r + MemGetLong(ls + LEX_CURRENT) - Asc("0")
        saveAndNext ls
        i = i + 1
    Loop
    esccheck ls, (r <= 255), "decimal escape too large"
    luaZ_buffremove MemGetLong(ls + LEX_BUFF), i
    readdecesc = r
End Function

' llex.c:382  static void read_string (LexState *ls, int del, SemInfo *seminfo)
Private Sub read_string(ByVal ls As Long, ByVal del As Long, ByVal seminfo As Long)
    Dim c As Long
    Dim saveNext As Boolean
    Dim noSave As Boolean

    saveAndNext ls                               ' keep delimiter
    Do While MemGetLong(ls + LEX_CURRENT) <> del
        Select Case MemGetLong(ls + LEX_CURRENT)
            Case EOZ
                lexerror ls, "unfinished string", TK_EOS
            Case 10, 13
                lexerror ls, "unfinished string", TK_STRING
            Case Asc("\")
                saveAndNext ls                   ' keep '\\' for errors
                c = 0
                saveNext = False
                noSave = False
                Select Case MemGetLong(ls + LEX_CURRENT)
                    Case Asc("a")
                        c = 7: saveNext = True
                    Case Asc("b")
                        c = 8: saveNext = True
                    Case Asc("f")
                        c = 12: saveNext = True
                    Case Asc("n")
                        c = 10: saveNext = True
                    Case Asc("r")
                        c = 13: saveNext = True
                    Case Asc("t")
                        c = 9: saveNext = True
                    Case Asc("v")
                        c = 11: saveNext = True
                    Case Asc("x")
                        c = readhexaesc(ls): saveNext = True
                    Case Asc("u")
                        utf8esc ls: noSave = True
                    Case 10, 13
                        inclinenumber ls: c = 10
                    Case Asc("\"), Asc(""""), Asc("'")
                        c = MemGetLong(ls + LEX_CURRENT): saveNext = True
                    Case EOZ
                        noSave = True            ' will raise an error next loop
                    Case Asc("z")
                        luaZ_buffremove MemGetLong(ls + LEX_BUFF), 1
                        nextChar ls              ' skip the 'z'
                        Do While lisspace(MemGetLong(ls + LEX_CURRENT))
                            If currIsNewline(ls) Then
                                inclinenumber ls
                            Else
                                nextChar ls
                            End If
                        Loop
                        noSave = True
                    Case Else
                        esccheck ls, lisdigit(MemGetLong(ls + LEX_CURRENT)), _
                                  "invalid escape sequence"
                        c = readdecesc(ls)       ' digital escape '\ddd'
                End Select
                If saveNext Then nextChar ls
                If Not noSave Then
                    luaZ_buffremove MemGetLong(ls + LEX_BUFF), 1  ' remove '\'
                    save ls, c
                End If
            Case Else
                saveAndNext ls
        End Select
    Loop
    saveAndNext ls                               ' skip delimiter
    MemPutLong seminfo, luaX_newstring(ls, _
        luaZ_buffer(MemGetLong(ls + LEX_BUFF)) + 1, _
        luaZ_bufflen(MemGetLong(ls + LEX_BUFF)) - 2)
End Sub

' llex.c:445  static int llex (LexState *ls, SemInfo *seminfo)
Private Function llex(ByVal ls As Long, ByVal seminfo As Long) As Long
    Dim cur As Long
    Dim sep As Long
    Dim ts As Long
    Dim c As Long

    luaZ_resetbuffer MemGetLong(ls + LEX_BUFF)
    Do
        cur = MemGetLong(ls + LEX_CURRENT)
        Select Case cur
            Case 10, 13                          ' line breaks
                inclinenumber ls
            Case 32, 12, 9, 11                   ' spaces
                nextChar ls
            Case Asc("-")                        ' '-' or '--' (comment)
                nextChar ls
                If MemGetLong(ls + LEX_CURRENT) <> Asc("-") Then
                    llex = Asc("-")
                    Exit Function
                End If
                nextChar ls
                If MemGetLong(ls + LEX_CURRENT) = Asc("[") Then
                    sep = skip_sep(ls)           ' long comment?
                    luaZ_resetbuffer MemGetLong(ls + LEX_BUFF)
                    If sep >= 2 Then
                        read_long_string ls, 0, sep
                        luaZ_resetbuffer MemGetLong(ls + LEX_BUFF)
                        GoTo continueLoop
                    End If
                End If
                Do While Not currIsNewline(ls) And _
                         MemGetLong(ls + LEX_CURRENT) <> EOZ
                    nextChar ls                  ' skip to end of line
                Loop
            Case Asc("[")                        ' long string or '['
                sep = skip_sep(ls)
                If sep >= 2 Then
                    read_long_string ls, seminfo, sep
                    llex = TK_STRING
                    Exit Function
                ElseIf sep = 0 Then
                    lexerror ls, "invalid long string delimiter", TK_STRING
                End If
                llex = Asc("[")
                Exit Function
            Case Asc("=")
                nextChar ls
                If check_next1(ls, Asc("=")) Then llex = TK_EQ Else llex = Asc("=")
                Exit Function
            Case Asc("<")
                nextChar ls
                If check_next1(ls, Asc("=")) Then
                    llex = TK_LE
                ElseIf check_next1(ls, Asc("<")) Then
                    llex = TK_SHL
                Else
                    llex = Asc("<")
                End If
                Exit Function
            Case Asc(">")
                nextChar ls
                If check_next1(ls, Asc("=")) Then
                    llex = TK_GE
                ElseIf check_next1(ls, Asc(">")) Then
                    llex = TK_SHR
                Else
                    llex = Asc(">")
                End If
                Exit Function
            Case Asc("/")
                nextChar ls
                If check_next1(ls, Asc("/")) Then llex = TK_IDIV Else llex = Asc("/")
                Exit Function
            Case Asc("~")
                nextChar ls
                If check_next1(ls, Asc("=")) Then llex = TK_NE Else llex = Asc("~")
                Exit Function
            Case Asc(":")
                nextChar ls
                If check_next1(ls, Asc(":")) Then llex = TK_DBCOLON Else llex = Asc(":")
                Exit Function
            Case Asc(""""), Asc("'")             ' short literal strings
                read_string ls, cur, seminfo
                llex = TK_STRING
                Exit Function
            Case Asc(".")                        ' '.', '..', '...', number
                saveAndNext ls
                If check_next1(ls, Asc(".")) Then
                    If check_next1(ls, Asc(".")) Then
                        llex = TK_DOTS
                    Else
                        llex = TK_CONCAT
                    End If
                    Exit Function
                ElseIf Not lisdigit(MemGetLong(ls + LEX_CURRENT)) Then
                    llex = Asc(".")
                    Exit Function
                Else
                    llex = read_numeral(ls, seminfo)
                    Exit Function
                End If
            Case Asc("0"), Asc("1"), Asc("2"), Asc("3"), Asc("4"), _
                 Asc("5"), Asc("6"), Asc("7"), Asc("8"), Asc("9")
                llex = read_numeral(ls, seminfo)
                Exit Function
            Case EOZ
                llex = TK_EOS
                Exit Function
            Case Else
                If lislalpha(cur) Then           ' identifier or keyword?
                    Do
                        saveAndNext ls
                    Loop While lislalnum(MemGetLong(ls + LEX_CURRENT))
                    ts = luaX_newstring(ls, luaZ_buffer(MemGetLong(ls + LEX_BUFF)), _
                                        luaZ_bufflen(MemGetLong(ls + LEX_BUFF)))
                    MemPutLong seminfo, ts
                    If MemGetByte(ts + TS_TT) = LUA_VSHRSTR And _
                       MemGetByte(ts + TS_EXTRA) > 0 Then
                        llex = MemGetByte(ts + TS_EXTRA) - 1 + FIRST_RESERVED
                    Else
                        llex = TK_NAME
                    End If
                    Exit Function
                Else                             ' single-char token
                    c = cur
                    nextChar ls
                    llex = c
                    Exit Function
                End If
        End Select
continueLoop:
    Loop
End Function

' llex.c:565  void luaX_next (LexState *ls)
Public Sub luaX_next(ByVal ls As Long)
    MemPutLong ls + LEX_LASTLINE, MemGetLong(ls + LEX_LINENUMBER)
    If MemGetLong(ls + LEX_LOOKAHEAD) <> TK_EOS Then
        ' ls->t = ls->lookahead
        MemCopy ls + LEX_T, ls + LEX_LOOKAHEAD, TK_SIZE
        MemPutLong ls + LEX_LOOKAHEAD, TK_EOS       ' discharge it
    Else
        MemPutLong ls + LEX_T, llex(ls, ls + LEX_T + 8)
    End If
End Sub

' llex.c:576  int luaX_lookahead (LexState *ls)
Public Function luaX_lookahead(ByVal ls As Long) As Long
    MemPutLong ls + LEX_LOOKAHEAD, llex(ls, ls + LEX_LOOKAHEAD + 8)
    luaX_lookahead = MemGetLong(ls + LEX_LOOKAHEAD)
End Function
