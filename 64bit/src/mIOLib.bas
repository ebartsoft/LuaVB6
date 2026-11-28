Attribute VB_Name = "mIOLib"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\liolib.c (841 lines)
' Header : lualib.h
' Role   : Standard I/O library (file handles, read/write, iterators, popen)
' Status : COMPLETE (verified by TestIOLib)
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'
' luaL_Stream is an 8-byte userdata:
'   +0 FILE *f
'   +4 lua_CFunction closef   (0 => closed)
'
' Standard streams come from msvcrt __iob_func; mCRT locates the three FILE
' structures by the classic 32-bit MSVCRT layout and validates them with
' _fileno. If that fails, CONIN$/CONOUT$ or a temporary file is used so that
' the handles always remain safe to use.
'
' Function checklist (source line, C name):
'   [x]    40 l_checkmode    [x]   163 io_type
'   [x]   177 f_tostring     [x]   187 tofile
'   [x]   201 newprefile     [x]   214 aux_close
'   [x]   222 f_close        [x]   228 io_close
'   [x]   235 f_gc           [x]   246 io_fclose
'   [x]   253 newfile        [x]   261 opencheck
'   [x]   269 io_open        [x]   284 io_pclose
'   [x]   291 io_popen       [x]   303 io_tmpfile
'   [x]   311 getiofile      [x]   321 g_iofile
'   [x]   338 io_input       [x]   343 io_output
'   [x]   366 aux_lines      [x]   377 f_lines
'   [x]   389 io_lines       [x]   441 nextc
'   [x]   457 test2          [x]   467 readdigits
'   [x]   480 read_number    [x]   514 test_eof
'   [x]   522 read_line      [x]   543 read_all
'   [x]   556 read_chars     [x]   569 g_read
'   [x]   620 io_read        [x]   625 f_read
'   [x]   633 io_readline    [x]   664 g_write
'   [x]   691 io_write       [x]   696 f_write
'   [x]   703 f_seek         [x]   723 f_setvbuf
'   [x]   737 io_flush       [x]   744 f_flush
'   [x]   797 createmeta     [x]   810 ioKeepStdOpen
'   [x]   819 createstdfile  [x]   832 luaopen_io
'===============================================================================
Option Explicit

Private Declare Function GetLastError Lib "kernel32" () As Long

' luaL_Stream
Private Const LSS_F As Long = 0
Private Const LSS_CLOSEF As Long = 4
Private Const LSS_SIZE As Long = 8

' RN (read_number state)
Private Const RN_F As Long = 0
Private Const RN_C As Long = 4
Private Const RN_N As Long = 8
Private Const RN_BUFF As Long = 12
Private Const RN_MAXLENNUM As Long = 200
Private Const RN_SIZE As Long = 216

Private Const LUAL_BUFFERSIZE As Long = 512
Private Const MAXARGLINE As Long = 250
Private Const EOF_CHAR As Long = -1

' MSVC setvbuf modes
Private Const MSVC_IOFBF As Long = 0
Private Const MSVC_IONBF As Long = 4
Private Const MSVC_IOLBF As Long = 64

' cached interned key strings
Private mKeyFile As Long
Private mKeyInput As Long
Private mKeyOutput As Long
Private mKeyStdin As Long
Private mKeyStdout As Long
Private mKeyStderr As Long
Private mKeyIndex As Long

' Captured address of ioKeepStdOpen, assigned in luaopen_io. A function cannot
' take its own AddressOf in VB6 without upsetting the parser, so the pointer is
' cached at module level instead.
Private mNoClosePtr As Long

Private Function KFile() As Long
    If mKeyFile = 0 Then mKeyFile = AllocCStringA("FILE*")
    KFile = mKeyFile
End Function
Private Function KInput() As Long
    If mKeyInput = 0 Then mKeyInput = AllocCStringA("_IO_input")
    KInput = mKeyInput
End Function
Private Function KOutput() As Long
    If mKeyOutput = 0 Then mKeyOutput = AllocCStringA("_IO_output")
    KOutput = mKeyOutput
End Function
Private Function KStdin() As Long
    If mKeyStdin = 0 Then mKeyStdin = AllocCStringA("stdin")
    KStdin = mKeyStdin
End Function
Private Function KStdout() As Long
    If mKeyStdout = 0 Then mKeyStdout = AllocCStringA("stdout")
    KStdout = mKeyStdout
End Function
Private Function KStderr() As Long
    If mKeyStderr = 0 Then mKeyStderr = AllocCStringA("stderr")
    KStderr = mKeyStderr
End Function
Private Function KIndex() As Long
    If mKeyIndex = 0 Then mKeyIndex = AllocCStringA("__index")
    KIndex = mKeyIndex
End Function

'--- small helpers --------------------------------------------------------------

Private Function SprintfI4(ByVal buf As Long, ByVal f As String, ByVal v As Long) As Long
    Dim p As Long
    p = AllocCStringA(f)
    SprintfI4 = crt_sprintf_i4(buf, p, v)
    MemFree p
End Function

Private Function SprintfR8(ByVal buf As Long, ByVal f As String, ByVal v As Double) As Long
    Dim p As Long
    p = AllocCStringA(f)
    SprintfR8 = crt_sprintf_r8(buf, p, v)
    MemFree p
End Function

Private Function SprintfI8(ByVal buf As Long, ByVal f As String, ByVal v As Currency) As Long
    Dim p As Long
    p = AllocCStringA(f)
    SprintfI8 = crt_sprintf_i8(buf, p, v)
    MemFree p
End Function

Private Function isSpaceC(ByVal c As Long) As Boolean
    isSpaceC = (c = 32 Or (c >= 9 And c <= 13))
End Function

Private Function isDigitC(ByVal c As Long) As Boolean
    isDigitC = (c >= 48 And c <= 57)
End Function

Private Function isXDigitC(ByVal c As Long) As Boolean
    isXDigitC = ((c >= 48 And c <= 57) Or (c >= 65 And c <= 70) Or _
                 (c >= 97 And c <= 102))
End Function

Private Function NewBuffer() As Long
    NewBuffer = MemAllocZero(528)
End Function

'--- file handle helpers --------------------------------------------------------

' liolib.c:158  #define tolstream(L) ((LStream *)luaL_checkudata(L, 1, LUA_FILEHANDLE))
Private Function tolstream(ByVal L As Long) As Long
    tolstream = luaL_checkudata(L, 1, KFile())
End Function

' liolib.c:160  #define isclosed(p) ((p)->closef == NULL)
Private Function isclosed(ByVal p As Long) As Boolean
    isclosed = (MemGetLong(p + LSS_CLOSEF) = 0)
End Function

' liolib.c:163  static int io_type (lua_State *L)
Private Function io_type(ByVal L As Long) As Long
    Dim p As Long
    luaL_checkany L, 1
    p = luaL_testudata(L, 1, KFile())
    If p = 0 Then
        lua_pushnil L
    ElseIf isclosed(p) Then
        lua_pushstring L, AllocCStringA("closed file")
    Else
        lua_pushstring L, AllocCStringA("file")
    End If
    io_type = 1
End Function

' liolib.c:177  static int f_tostring (lua_State *L)
Private Function f_tostring(ByVal L As Long) As Long
    Dim p As Long
    Dim s As Long
    p = tolstream(L)
    If isclosed(p) Then
        lua_pushstring L, AllocCStringA("file (closed)")
    Else
        s = AllocCStringA("file (0x" & Hex$(MemGetLong(p + LSS_F)) & ")")
        lua_pushstring L, s
        MemFree s
    End If
    f_tostring = 1
End Function

' liolib.c:187  static FILE *tofile (lua_State *L)
Private Function tofile(ByVal L As Long) As Long
    Dim p As Long
    p = tolstream(L)
    If isclosed(p) Then
        tofile = luaL_error(L, "attempt to use a closed file")
        Exit Function
    End If
    tofile = MemGetLong(p + LSS_F)
End Function

' liolib.c:201  static LStream *newprefile (lua_State *L)
Private Function newprefile(ByVal L As Long) As Long
    Dim p As Long
    p = lua_newuserdatauv(L, LSS_SIZE, 0)
    MemPutLong p + LSS_CLOSEF, 0
    luaL_setmetatable L, KFile()
    newprefile = p
End Function

' liolib.c:214  static int aux_close (lua_State *L)
Private Function aux_close(ByVal L As Long) As Long
    Dim p As Long
    Dim cf As Long
    p = tolstream(L)
    cf = MemGetLong(p + LSS_CLOSEF)
    MemPutLong p + LSS_CLOSEF, 0
    aux_close = CallCFunction(cf, L)
End Function

' liolib.c:222  static int f_close (lua_State *L)
Private Function f_close(ByVal L As Long) As Long
    Dim dummy As Long
    dummy = tofile(L)
    f_close = aux_close(L)
End Function

' liolib.c:228  static int io_close (lua_State *L)
Private Function io_close(ByVal L As Long) As Long
    If lua_isnone(L, 1) <> 0 Then
        lua_getfield L, LUA_REGISTRYINDEX, KOutput()
    End If
    io_close = f_close(L)
End Function

' liolib.c:235  static int f_gc (lua_State *L)
Private Function f_gc(ByVal L As Long) As Long
    Dim p As Long
    p = tolstream(L)
    If Not isclosed(p) Then
        If MemGetLong(p + LSS_F) <> 0 Then
            Dim dummy As Long
            dummy = aux_close(L)
        End If
    End If
    f_gc = 0
End Function

' liolib.c:246  static int io_fclose (lua_State *L)
Private Function io_fclose(ByVal L As Long) As Long
    Dim p As Long
    p = tolstream(L)
    io_fclose = luaL_fileresult(L, IIf(crt_fclose(MemGetLong(p + LSS_F)) = 0, 1, 0), 0)
End Function

' liolib.c:253  static LStream *newfile (lua_State *L)
Private Function newfile(ByVal L As Long) As Long
    Dim p As Long
    p = newprefile(L)
    MemPutLong p + LSS_F, 0
    MemPutLong p + LSS_CLOSEF, FnPtr(AddressOf io_fclose)
    newfile = p
End Function

' liolib.c:261  static void opencheck (lua_State *L, const char *fname,
'                                     const char *mode)
Private Sub opencheck(ByVal L As Long, ByVal fname As Long, ByVal mode As Long)
    Dim p As Long
    p = newfile(L)
    MemPutLong p + LSS_F, crt_fopen(fname, mode)
    If MemGetLong(p + LSS_F) = 0 Then
        luaL_error2 L, "cannot open file '%s' (%s)", fname, crt_strerror(GetLastError())
    End If
End Sub

' liolib.c:269  static int io_open (lua_State *L)
Private Function io_open(ByVal L As Long) As Long
    Dim filename As Long
    Dim mode As Long
    Dim modePtr As Long
    Dim p As Long
    filename = luaL_checkstring(L, 1)
    modePtr = luaL_optstring(L, 2, AllocCStringA("r"))
    p = newfile(L)
    luaL_argcheck L, l_checkmode(modePtr), 2, AllocCStringA("invalid mode")
    MemPutLong p + LSS_F, crt_fopen(filename, modePtr)
    If MemGetLong(p + LSS_F) = 0 Then
        io_open = luaL_fileresult(L, 0, filename)
    Else
        io_open = 1
    End If
End Function

' liolib.c:40  static int l_checkmode (const char *mode)
Private Function l_checkmode(ByVal mode As Long) As Boolean
    Dim m As Long
    Dim c As Long
    If MemGetByte(mode) = 0 Then Exit Function
    c = MemGetByte(mode)
    If c <> Asc("r") And c <> Asc("w") And c <> Asc("a") Then Exit Function
    m = mode + 1
    If MemGetByte(m) = Asc("+") Then m = m + 1
    Do While MemGetByte(m) <> 0
        If MemGetByte(m) <> Asc("b") Then Exit Function
        m = m + 1
    Loop
    l_checkmode = True
End Function

' liolib.c:69  #define l_checkmodep(m) ... (Windows form)
Private Function l_checkmodep(ByVal mode As Long) As Boolean
    Dim c0 As Long
    Dim c1 As Long
    c0 = MemGetByte(mode)
    If c0 <> Asc("r") And c0 <> Asc("w") Then Exit Function
    c1 = MemGetByte(mode + 1)
    If c1 = 0 Then
        l_checkmodep = True
    ElseIf (c1 = Asc("b") Or c1 = Asc("t")) And MemGetByte(mode + 2) = 0 Then
        l_checkmodep = True
    End If
End Function

' liolib.c:284  static int io_pclose (lua_State *L)
Private Function io_pclose(ByVal L As Long) As Long
    Dim p As Long
    p = tolstream(L)
    io_pclose = luaL_execresult(L, crt_pclose(MemGetLong(p + LSS_F)))
End Function

' liolib.c:291  static int io_popen (lua_State *L)
Private Function io_popen(ByVal L As Long) As Long
    Dim filename As Long
    Dim mode As Long
    Dim p As Long
    filename = luaL_checkstring(L, 1)
    mode = luaL_optstring(L, 2, AllocCStringA("r"))
    p = newprefile(L)
    luaL_argcheck L, l_checkmodep(mode), 2, AllocCStringA("invalid mode")
    MemPutLong p + LSS_F, crt_popen(filename, mode)
    MemPutLong p + LSS_CLOSEF, FnPtr(AddressOf io_pclose)
    If MemGetLong(p + LSS_F) = 0 Then
        io_popen = luaL_fileresult(L, 0, filename)
    Else
        io_popen = 1
    End If
End Function

' liolib.c:303  static int io_tmpfile (lua_State *L)
Private Function io_tmpfile(ByVal L As Long) As Long
    Dim p As Long
    p = newfile(L)
    MemPutLong p + LSS_F, crt_tmpfile()
    If MemGetLong(p + LSS_F) = 0 Then
        io_tmpfile = luaL_fileresult(L, 0, 0)
    Else
        io_tmpfile = 1
    End If
End Function

' liolib.c:311  static FILE *getiofile (lua_State *L, const char *findex)
Private Function getiofile(ByVal L As Long, ByVal findex As Long) As Long
    Dim p As Long
    lua_getfield L, LUA_REGISTRYINDEX, findex
    p = lua_touserdata(L, -1)
    If isclosed(p) Then
        getiofile = luaL_error1(L, "default %s file is closed", findex + 4)
        Exit Function
    End If
    getiofile = MemGetLong(p + LSS_F)
End Function

' liolib.c:321  static int g_iofile (lua_State *L, const char *f, const char *mode)
Private Function g_iofile(ByVal L As Long, ByVal f As Long, ByVal mode As Long) As Long
    Dim filename As Long
    Dim dummy As Long
    If lua_isnoneornil(L, 1) = 0 Then
        filename = lua_tostring(L, 1)
        If filename <> 0 Then
            opencheck L, filename, mode
        Else
            dummy = tofile(L)
            lua_pushvalue L, 1
        End If
        lua_setfield L, LUA_REGISTRYINDEX, f
    End If
    lua_getfield L, LUA_REGISTRYINDEX, f
    g_iofile = 1
End Function

' liolib.c:338  static int io_input (lua_State *L)
Private Function io_input(ByVal L As Long) As Long
    io_input = g_iofile(L, KInput(), AllocCStringA("r"))
End Function

' liolib.c:343  static int io_output (lua_State *L)
Private Function io_output(ByVal L As Long) As Long
    io_output = g_iofile(L, KOutput(), AllocCStringA("w"))
End Function

' liolib.c:348  static int io_readline (lua_State *L)
' (body at the end of this module)

' liolib.c:366  static void aux_lines (lua_State *L, int toclose)
Private Sub aux_lines(ByVal L As Long, ByVal toclose As Long)
    Dim n As Long
    n = lua_gettop(L) - 1
    luaL_argcheck L, (n <= MAXARGLINE), MAXARGLINE + 2, _
                   AllocCStringA("too many arguments")
    lua_pushvalue L, 1
    lua_pushinteger L, n
    lua_pushboolean L, toclose
    lua_rotate L, 2, 3
    lua_pushcclosure L, FnPtr(AddressOf io_readline), 3 + n
End Sub

' liolib.c:377  static int f_lines (lua_State *L)
Private Function f_lines(ByVal L As Long) As Long
    Dim dummy As Long
    dummy = tofile(L)
    aux_lines L, 0
    f_lines = 1
End Function

' liolib.c:389  static int io_lines (lua_State *L)
Private Function io_lines(ByVal L As Long) As Long
    Dim toclose As Long
    Dim filename As Long
    If lua_isnone(L, 1) <> 0 Then lua_pushnil L
    If lua_isnil(L, 1) <> 0 Then
        lua_getfield L, LUA_REGISTRYINDEX, KInput()
        lua_replace L, 1
        Dim dummy As Long
        dummy = tofile(L)
        toclose = 0
    Else
        filename = luaL_checkstring(L, 1)
        opencheck L, filename, AllocCStringA("r")
        lua_replace L, 1
        toclose = 1
    End If
    aux_lines L, toclose
    If toclose <> 0 Then
        lua_pushnil L
        lua_pushnil L
        lua_pushvalue L, 1
        io_lines = 4
    Else
        io_lines = 1
    End If
End Function

'--- read -----------------------------------------------------------------------

' liolib.c:441  static int nextc (RN *rn)
Private Function nextc(ByVal rn As Long) As Boolean
    If MemGetLong(rn + RN_N) >= RN_MAXLENNUM Then
        MemPutByte rn + RN_BUFF, 0
        Exit Function
    End If
    MemPutByte rn + RN_BUFF + MemGetLong(rn + RN_N), MemGetLong(rn + RN_C)
    MemPutLong rn + RN_N, MemGetLong(rn + RN_N) + 1
    MemPutLong rn + RN_C, crt_getc(MemGetLong(rn + RN_F))
    nextc = True
End Function

' liolib.c:457  static int test2 (RN *rn, const char *set)
Private Function test2(ByVal rn As Long, ByVal set0 As Long, ByVal set1 As Long) As Boolean
    Dim c As Long
    c = MemGetLong(rn + RN_C)
    If c = set0 Or c = set1 Then
        test2 = nextc(rn)
    End If
End Function

' liolib.c:467  static int readdigits (RN *rn, int hex)
Private Function readdigits(ByVal rn As Long, ByVal hex As Boolean) As Long
    Dim cnt As Long
    Do While IIf(hex, isXDigitC(MemGetLong(rn + RN_C)), isDigitC(MemGetLong(rn + RN_C)))
        If Not nextc(rn) Then Exit Do
        cnt = cnt + 1
    Loop
    readdigits = cnt
End Function

' liolib.c:480  static int read_number (lua_State *L, FILE *f)
Private Function read_number(ByVal L As Long, ByVal f As Long) As Long
    Dim rn As Long
    Dim count As Long
    Dim hex As Boolean
    Dim decp0 As Long
    Dim decp1 As Long
    Dim c As Long
    Dim e0 As Long
    Dim e1 As Long

    rn = MemAllocZero(RN_SIZE)
    MemPutLong rn + RN_F, f
    MemPutLong rn + RN_N, 0
    decp0 = Asc(".")
    decp1 = Asc(".")
    Do
        c = crt_getc(f)
    Loop While isSpaceC(c)
    MemPutLong rn + RN_C, c
    test2 rn, Asc("-"), Asc("+")
    If test2(rn, Asc("0"), Asc("0")) Then
        If test2(rn, Asc("x"), Asc("X")) Then
            hex = True
        Else
            count = 1
        End If
    End If
    count = count + readdigits(rn, hex)
    If test2(rn, decp0, decp1) Then count = count + readdigits(rn, hex)
    If hex Then
        e0 = Asc("p"): e1 = Asc("P")
    Else
        e0 = Asc("e"): e1 = Asc("E")
    End If
    If count > 0 And test2(rn, e0, e1) Then
        test2 rn, Asc("-"), Asc("+")
        readdigits rn, False
    End If
    crt_ungetc MemGetLong(rn + RN_C), f
    MemPutByte rn + RN_BUFF + MemGetLong(rn + RN_N), 0
    If lua_stringtonumber(L, rn + RN_BUFF) <> 0 Then
        read_number = 1
    Else
        lua_pushnil L
        read_number = 0
    End If
    MemFree rn
End Function

' liolib.c:514  static int test_eof (lua_State *L, FILE *f)
Private Function test_eof(ByVal L As Long, ByVal f As Long) As Long
    Dim c As Long
    c = crt_getc(f)
    crt_ungetc c, f
    lua_pushstring L, AllocCStringA("")
    If c <> EOF_CHAR Then test_eof = 1 Else test_eof = 0
End Function

' liolib.c:522  static int read_line (lua_State *L, FILE *f, int chop)
Private Function read_line(ByVal L As Long, ByVal f As Long, ByVal chop As Long) As Long
    Dim b As Long
    Dim buff As Long
    Dim i As Long
    Dim c As Long
    b = NewBuffer()
    luaL_buffinit L, b
    Do
        buff = luaL_prepbuffsize(b, LUAL_BUFFERSIZE)
        i = 0
        c = 0
        Do While i < LUAL_BUFFERSIZE
            c = crt_getc(f)
            If c = EOF_CHAR Then Exit Do
            If c = Asc(Chr$(10)) Then Exit Do
            MemPutByte buff + i, c
            i = i + 1
        Loop
        luaL_addsize b, i
    Loop While c <> EOF_CHAR And c <> Asc(Chr$(10))
    If chop = 0 And c = Asc(Chr$(10)) Then luaL_addchar b, c
    luaL_pushresult b
    MemFree b
    If c = Asc(Chr$(10)) Then
        read_line = 1
    ElseIf lua_rawlen(L, -1) > 0 Then
        read_line = 1
    Else
        read_line = 0
    End If
End Function

' liolib.c:543  static void read_all (lua_State *L, FILE *f)
Private Sub read_all(ByVal L As Long, ByVal f As Long)
    Dim nr As Long
    Dim b As Long
    Dim p As Long
    b = NewBuffer()
    luaL_buffinit L, b
    Do
        p = luaL_prepbuffsize(b, LUAL_BUFFERSIZE)
        nr = crt_fread(p, 1, LUAL_BUFFERSIZE, f)
        luaL_addsize b, nr
    Loop While nr = LUAL_BUFFERSIZE
    luaL_pushresult b
    MemFree b
End Sub

' liolib.c:556  static int read_chars (lua_State *L, FILE *f, size_t n)
Private Function read_chars(ByVal L As Long, ByVal f As Long, ByVal n As Long) As Long
    Dim nr As Long
    Dim p As Long
    Dim b As Long
    b = NewBuffer()
    luaL_buffinit L, b
    p = luaL_prepbuffsize(b, n)
    nr = crt_fread(p, 1, n, f)
    luaL_addsize b, nr
    luaL_pushresult b
    MemFree b
    If nr > 0 Then read_chars = 1 Else read_chars = 0
End Function

' liolib.c:569  static int g_read (lua_State *L, FILE *f, int first)
Private Function g_read(ByVal L As Long, ByVal f As Long, ByVal first As Long) As Long
    Dim nargs As Long
    Dim n As Long
    Dim success As Long
    Dim lenVal As Long
    Dim p As Long

    nargs = lua_gettop(L) - 1
    crt_clearerr f
    If nargs = 0 Then
        success = read_line(L, f, 1)
        n = first + 1
    Else
        luaL_checkstack L, nargs + LUA_MINSTACK, AllocCStringA("too many arguments")
        success = 1
        n = first
        Do While nargs > 0 And success <> 0
            nargs = nargs - 1
            If lua_type(L, n) = LUA_TNUMBER Then
                lenVal = luaL_checkinteger(L, n)
                If lenVal = 0 Then
                    success = test_eof(L, f)
                Else
                    success = read_chars(L, f, lenVal)
                End If
            Else
                p = luaL_checkstring(L, n)
                If MemGetByte(p) = Asc("*") Then p = p + 1
                Select Case MemGetByte(p)
                    Case Asc("n")
                        success = read_number(L, f)
                    Case Asc("l")
                        success = read_line(L, f, 1)
                    Case Asc("L")
                        success = read_line(L, f, 0)
                    Case Asc("a")
                        read_all L, f
                        success = 1
                    Case Else
                        g_read = luaL_argerror(L, n, AllocCStringA("invalid format"))
                        Exit Function
                End Select
            End If
            n = n + 1
        Loop
    End If
    If crt_ferror(f) <> 0 Then
        g_read = luaL_fileresult(L, 0, 0)
        Exit Function
    End If
    If success = 0 Then
        lua_pop L, 1
        lua_pushnil L
    End If
    g_read = n - first
End Function

' liolib.c:620  static int io_read (lua_State *L)
Private Function io_read(ByVal L As Long) As Long
    io_read = g_read(L, getiofile(L, KInput()), 1)
End Function

' liolib.c:625  static int f_read (lua_State *L)
Private Function f_read(ByVal L As Long) As Long
    f_read = g_read(L, tofile(L), 2)
End Function

'--- write ----------------------------------------------------------------------

' liolib.c:664  static int g_write (lua_State *L, FILE *f, int arg)
Private Function g_write(ByVal L As Long, ByVal f As Long, ByVal arg As Long) As Long
    Dim nargs As Long
    Dim status As Long
    Dim lenVal As Long
    Dim s As Long
    Dim buf As Long
    Dim w As Long

    nargs = lua_gettop(L) - arg
    status = 1
    Do While nargs > 0
        If lua_type(L, arg) = LUA_TNUMBER Then
            buf = MemAlloc(128)
            If lua_isinteger(L, arg) <> 0 Then
                lenVal = SprintfI8(buf, "%I64d", lua_tointeger64(L, arg))
            Else
                lenVal = SprintfR8(buf, "%.14g", lua_tonumberx(L, arg, 0))
            End If
            If lenVal > 0 Then
                w = crt_fwrite(buf, 1, lenVal, f)
                If w <> lenVal Then status = 0
            Else
                status = 0
            End If
            MemFree buf
        Else
            lenVal = 0
            s = luaL_checklstring(L, arg, VarPtr(lenVal))
            If crt_fwrite(s, 1, lenVal, f) <> lenVal Then status = 0
        End If
        arg = arg + 1
        nargs = nargs - 1
    Loop
    If status <> 0 Then
        g_write = 1
    Else
        g_write = luaL_fileresult(L, 0, 0)
    End If
End Function

' liolib.c:691  static int io_write (lua_State *L)
Private Function io_write(ByVal L As Long) As Long
    io_write = g_write(L, getiofile(L, KOutput()), 1)
End Function

' liolib.c:696  static int f_write (lua_State *L)
Private Function f_write(ByVal L As Long) As Long
    Dim f As Long
    f = tofile(L)
    lua_pushvalue L, 1
    f_write = g_write(L, f, 2)
End Function

' liolib.c:703  static int f_seek (lua_State *L)
Private Function f_seek(ByVal L As Long) As Long
    Dim modes(0 To 2) As Long
    Dim names(0 To 3) As Long
    Dim f As Long
    Dim op As Long
    Dim p3 As Long
    Dim i As Long

    f = tofile(L)
    modes(0) = 0: modes(1) = 1: modes(2) = 2
    names(0) = AllocCStringA("set")
    names(1) = AllocCStringA("cur")
    names(2) = AllocCStringA("end")
    names(3) = 0
    op = luaL_checkoption(L, 2, AllocCStringA("cur"), VarPtr(names(0)))
    p3 = luaL_optinteger(L, 3, 0)
    If crt_fseek(f, p3, modes(op)) <> 0 Then
        f_seek = luaL_fileresult(L, 0, 0)
    Else
        lua_pushinteger L, crt_ftell(f)
        f_seek = 1
    End If
    For i = 0 To 2
        MemFree names(i)
    Next i
End Function

' liolib.c:723  static int f_setvbuf (lua_State *L)
Private Function f_setvbuf(ByVal L As Long) As Long
    Dim modes(0 To 2) As Long
    Dim names(0 To 3) As Long
    Dim f As Long
    Dim op As Long
    Dim sz As Long
    Dim res As Long
    Dim i As Long

    f = tofile(L)
    modes(0) = MSVC_IONBF: modes(1) = MSVC_IOFBF: modes(2) = MSVC_IOLBF
    names(0) = AllocCStringA("no")
    names(1) = AllocCStringA("full")
    names(2) = AllocCStringA("line")
    names(3) = 0
    op = luaL_checkoption(L, 2, 0, VarPtr(names(0)))
    sz = luaL_optinteger(L, 3, LUAL_BUFFERSIZE)
    res = crt_setvbuf(f, 0, modes(op), sz)
    f_setvbuf = luaL_fileresult(L, IIf(res = 0, 1, 0), 0)
    For i = 0 To 2
        MemFree names(i)
    Next i
End Function

' liolib.c:737  static int io_flush (lua_State *L)
Private Function io_flush(ByVal L As Long) As Long
    Dim f As Long
    f = getiofile(L, KOutput())
    io_flush = luaL_fileresult(L, IIf(crt_fflush(f) = 0, 1, 0), 0)
End Function

' liolib.c:744  static int f_flush (lua_State *L)
Private Function f_flush(ByVal L As Long) As Long
    Dim f As Long
    f = tofile(L)
    f_flush = luaL_fileresult(L, IIf(crt_fflush(f) = 0, 1, 0), 0)
End Function

'--- registration ---------------------------------------------------------------

' liolib.c:810  static int ioKeepStdOpen (lua_State *L)
Private Function ioKeepStdOpen(ByVal L As Long) As Long
    Dim p As Long
    p = tolstream(L)
    MemPutLong p + LSS_CLOSEF, mNoClosePtr
    lua_pushnil L
    lua_pushstring L, AllocCStringA("cannot close standard file")
    ioKeepStdOpen = 2
End Function

' liolib.c:797  static void createmeta (lua_State *L)
Private Sub createmeta(ByVal L As Long)
    Dim metameth(0 To 9) As Long
    Dim meth(0 To 15) As Long
    Dim i As Long

    metameth(0) = AllocCStringA("__index"): metameth(1) = 0
    metameth(2) = AllocCStringA("__gc"):    metameth(3) = FnPtr(AddressOf f_gc)
    metameth(4) = AllocCStringA("__close"): metameth(5) = FnPtr(AddressOf f_gc)
    metameth(6) = AllocCStringA("__tostring"): metameth(7) = FnPtr(AddressOf f_tostring)
    metameth(8) = 0: metameth(9) = 0

    meth(0) = AllocCStringA("read"):    meth(1) = FnPtr(AddressOf f_read)
    meth(2) = AllocCStringA("write"):   meth(3) = FnPtr(AddressOf f_write)
    meth(4) = AllocCStringA("lines"):   meth(5) = FnPtr(AddressOf f_lines)
    meth(6) = AllocCStringA("flush"):   meth(7) = FnPtr(AddressOf f_flush)
    meth(8) = AllocCStringA("seek"):    meth(9) = FnPtr(AddressOf f_seek)
    meth(10) = AllocCStringA("close"):  meth(11) = FnPtr(AddressOf f_close)
    meth(12) = AllocCStringA("setvbuf"): meth(13) = FnPtr(AddressOf f_setvbuf)
    meth(14) = 0: meth(15) = 0

    luaL_newmetatable L, KFile()
    luaL_setfuncs L, VarPtr(metameth(0)), 0
    lua_createtable L, 0, 7
    luaL_setfuncs L, VarPtr(meth(0)), 0
    lua_setfield L, -2, KIndex()
    lua_pop L, 1

    For i = 0 To 6 Step 2
        MemFree metameth(i)
    Next i
    For i = 0 To 12 Step 2
        MemFree meth(i)
    Next i
End Sub


' liolib.c:819  static void createstdfile (lua_State *L, FILE *f, const char *k,
'                                      const char *fname)
Private Sub createstdfile(ByVal L As Long, ByVal f As Long, ByVal k As Long, _
                          ByVal fname As Long)
    Dim p As Long
    p = newprefile(L)
    MemPutLong p + LSS_F, f
    MemPutLong p + LSS_CLOSEF, mNoClosePtr
    If k <> 0 Then
        lua_pushvalue L, -1
        lua_setfield L, LUA_REGISTRYINDEX, k
    End If
    lua_setfield L, -2, fname
End Sub

' Safe standard streams for the GUI-subsystem executable.
Private Function StdFileFor(ByVal which As Long) As Long
    Dim p As Long
    Dim m As Long
    Dim nm As Long
    p = crt_stdstream(which)
    If p <> 0 Then
        StdFileFor = p
        Exit Function
    End If
    If which = 0 Then
        nm = AllocCStringA("CONIN$")
        m = AllocCStringA("r")
    Else
        nm = AllocCStringA("CONOUT$")
        m = AllocCStringA("w")
    End If
    p = crt_fopen(nm, m)
    MemFree nm
    MemFree m
    If p = 0 Then p = crt_tmpfile()
    StdFileFor = p
End Function

' liolib.c:832  LUAMOD_API int luaopen_io (lua_State *L)
Public Function luaopen_io(ByVal L As Long) As Long
    Dim regs(0 To 23) As Long
    Dim i As Long

    regs(0) = AllocCStringA("close"):   regs(1) = FnPtr(AddressOf io_close)
    regs(2) = AllocCStringA("flush"):   regs(3) = FnPtr(AddressOf io_flush)
    regs(4) = AllocCStringA("input"):   regs(5) = FnPtr(AddressOf io_input)
    regs(6) = AllocCStringA("lines"):   regs(7) = FnPtr(AddressOf io_lines)
    regs(8) = AllocCStringA("open"):    regs(9) = FnPtr(AddressOf io_open)
    regs(10) = AllocCStringA("output"): regs(11) = FnPtr(AddressOf io_output)
    regs(12) = AllocCStringA("popen"):  regs(13) = FnPtr(AddressOf io_popen)
    regs(14) = AllocCStringA("read"):   regs(15) = FnPtr(AddressOf io_read)
    regs(16) = AllocCStringA("tmpfile"): regs(17) = FnPtr(AddressOf io_tmpfile)
    regs(18) = AllocCStringA("type"):   regs(19) = FnPtr(AddressOf io_type)
    regs(20) = AllocCStringA("write"):  regs(21) = FnPtr(AddressOf io_write)
    regs(22) = 0: regs(23) = 0

    mNoClosePtr = FnPtr(AddressOf ioKeepStdOpen)
    lua_createtable L, 0, 11
    luaL_setfuncs L, VarPtr(regs(0)), 0
    For i = 0 To 21 Step 2
        MemFree regs(i)
    Next i

    createmeta L
    createstdfile L, StdFileFor(0), KInput(), KStdin()
    createstdfile L, StdFileFor(1), KOutput(), KStdout()
    createstdfile L, StdFileFor(2), 0, KStderr()
    luaopen_io = 1
End Function

'===============================================================================
' io_readline is referenced by aux_lines before its body, so it is defined at
' the end of the module. (VB6 allows forward references inside one module.)
'===============================================================================
Private Function io_readline(ByVal L As Long) As Long
    Dim p As Long
    Dim i As Long
    Dim n As Long
    Dim dummy As Long

    p = lua_touserdata(L, lua_upvalueindex(1))
    n = lua_tointeger(L, lua_upvalueindex(2))
    If isclosed(p) Then
        io_readline = luaL_error(L, "file is already closed")
        Exit Function
    End If
    lua_settop L, 1
    luaL_checkstack L, n, AllocCStringA("too many arguments")
    For i = 1 To n
        lua_pushvalue L, lua_upvalueindex(3 + i)
    Next i
    n = g_read(L, MemGetLong(p + LSS_F), 2)
    If lua_toboolean(L, -n) <> 0 Then
        io_readline = n
        Exit Function
    End If
    If n > 1 Then
        io_readline = luaL_error1(L, "%s", lua_tostring(L, -n + 1))
        Exit Function
    End If
    If lua_toboolean(L, lua_upvalueindex(3)) <> 0 Then
        lua_settop L, 0
        lua_pushvalue L, lua_upvalueindex(1)
        dummy = aux_close(L)
    End If
    io_readline = 0
End Function
