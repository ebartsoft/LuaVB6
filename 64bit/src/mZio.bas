Attribute VB_Name = "mZio"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\lzio.c (68 lines)
' Header : lzio.h
' Role   : Buffered reader used by the lexer and the undumper
' Status : TRANSLATED
'
' Function checklist (source line, C name):
'   [x]    23  luaZ_fill
'   [x]    38  luaZ_init
'   [x]    48  luaZ_read
'
' lzio.h macro translations (zgetc, Mbuffer accessors) are at the end.
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'===============================================================================
Option Explicit

' #define EOZ (-1) is defined in mConf (it also belongs to lzio.h).

' lzio.c:23  int luaZ_fill (ZIO *z)
Public Function luaZ_fill(ByVal z As Long) As Long
    Dim size As Long
    Dim L As Long
    Dim buff As Long

    L = MemGetLong(z + Z_L)
    ' lua_unlock(L) / lua_lock(L) are no-ops in this build (luaconf.h default).
    size = 0
    buff = CallReader(MemGetLong(z + Z_READER), L, MemGetLong(z + Z_DATA), VarPtr(size))
    If buff = 0 Or size = 0 Then
        luaZ_fill = EOZ
        Exit Function
    End If
    MemPutLong z + Z_N, size - 1       ' discount char being returned
    MemPutLong z + Z_P, buff
    Dim c As Long
    c = MemGetByte(buff)               ' cast_uchar(*(z->p++))
    MemPutLong z + Z_P, buff + 1
    luaZ_fill = c
End Function

' lzio.c:38  void luaZ_init (lua_State *L, ZIO *z, lua_Reader reader, void *data)
Public Sub luaZ_init(ByVal L As Long, ByVal z As Long, ByVal reader As Long, ByVal data As Long)
    MemPutLong z + Z_L, L
    MemPutLong z + Z_READER, reader
    MemPutLong z + Z_DATA, data
    MemPutLong z + Z_N, 0
    MemPutLong z + Z_P, 0
End Sub

' lzio.c:48  size_t luaZ_read (ZIO *z, void *b, size_t n)
Public Function luaZ_read(ByVal z As Long, ByVal b As Long, ByVal n As Long) As Long
    Dim m As Long
    Dim zn As Long

    Do While n <> 0
        zn = MemGetLong(z + Z_N)
        If zn = 0 Then                 ' no bytes in buffer?
            If luaZ_fill(z) = EOZ Then ' try to read more
                luaZ_read = n          ' no more input; return missing bytes
                Exit Function
            Else
                ' luaZ_fill consumed the first byte; put it back. The new
                ' buffer length must be read after the fill (C's z->n++).
                MemPutLong z + Z_N, MemGetLong(z + Z_N) + 1
                MemPutLong z + Z_P, MemGetLong(z + Z_P) - 1
            End If
        End If
        zn = MemGetLong(z + Z_N)
        If U32LessEq(n, zn) Then m = n Else m = zn   ' min. between n and z->n
        MemCopy b, MemGetLong(z + Z_P), m
        MemPutLong z + Z_N, zn - m
        MemPutLong z + Z_P, MemGetLong(z + Z_P) + m
        b = b + m
        n = n - m
    Loop
    luaZ_read = 0
End Function

'--- lzio.h macros --------------------------------------------------------------

' #define zgetc(z) (((z)->n--) > 0 ? cast_uchar(*(z)->p++) : luaZ_fill(z))
' Buffer sizes never approach 2^31, so the unsigned comparison can be done on
' the signed Long bit pattern.
Public Function zgetc(ByVal z As Long) As Long
    Dim n As Long
    Dim p As Long
    n = MemGetLong(z + Z_N)
    MemPutLong z + Z_N, n - 1
    If n > 0 Then
        p = MemGetLong(z + Z_P)
        MemPutLong z + Z_P, p + 1
        zgetc = MemGetByte(p)
    Else
        zgetc = luaZ_fill(z)
    End If
End Function

' #define luaZ_initbuffer(L, buff) ((buff)->buffer = NULL, (buff)->buffsize = 0)
Public Sub luaZ_initbuffer(ByVal L As Long, ByVal buff As Long)
    MemPutLong buff + MB_BUFFER, 0
    MemPutLong buff + MB_BUFFSIZE, 0
End Sub

' #define luaZ_buffer(buff) ((buff)->buffer)
Public Function luaZ_buffer(ByVal buff As Long) As Long
    luaZ_buffer = MemGetLong(buff + MB_BUFFER)
End Function

' #define luaZ_sizebuffer(buff) ((buff)->buffsize)
Public Function luaZ_sizebuffer(ByVal buff As Long) As Long
    luaZ_sizebuffer = MemGetLong(buff + MB_BUFFSIZE)
End Function

' #define luaZ_bufflen(buff) ((buff)->n)
Public Function luaZ_bufflen(ByVal buff As Long) As Long
    luaZ_bufflen = MemGetLong(buff + MB_N)
End Function

' #define luaZ_buffremove(buff,i) ((buff)->n -= (i))
Public Sub luaZ_buffremove(ByVal buff As Long, ByVal i As Long)
    MemPutLong buff + MB_N, MemGetLong(buff + MB_N) - i
End Sub

' #define luaZ_resetbuffer(buff) ((buff)->n = 0)
Public Sub luaZ_resetbuffer(ByVal buff As Long)
    MemPutLong buff + MB_N, 0
End Sub

' #define luaZ_resizebuffer(L, buff, size) \
'   ((buff)->buffer = luaM_reallocvchar(L, (buff)->buffer, \
'                                       (buff)->buffsize, size), \
'    (buff)->buffsize = size)
Public Sub luaZ_resizebuffer(ByVal L As Long, ByVal buff As Long, ByVal size As Long)
    MemPutLong buff + MB_BUFFER, luaM_reallocvchar(L, MemGetLong(buff + MB_BUFFER), _
                                                   MemGetLong(buff + MB_BUFFSIZE), size)
    MemPutLong buff + MB_BUFFSIZE, size
End Sub

' #define luaZ_freebuffer(L, buff) luaZ_resizebuffer(L, buff, 0)
Public Sub luaZ_freebuffer(ByVal L As Long, ByVal buff As Long)
    luaZ_resizebuffer L, buff, 0
End Sub
