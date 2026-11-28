Attribute VB_Name = "mString"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\lstring.c (274 lines)
' Header : lstring.h
' Role   : String table, short-string interning, long strings, userdata
' Status : TRANSLATED (lstring.c 1:1)
'
' Function checklist (source line, C name):
'   [x]    34  luaS_eqlngstr
'   [x]    43  luaS_hash
'   [x]    51  luaS_hashlongstr
'   [x]    62  tablerehash
'   [x]    85  luaS_resize
'   [x]   110  luaS_clearcache
'   [x]   123  luaS_init
'   [x]   143  createstrobj
'   [x]   157  luaS_createlngstrobj
'   [x]   165  luaS_remove
'   [x]   175  growstrtab
'   [x]   189  internshrstr
'   [x]   222  luaS_newlstr
'   [x]   242  luaS_new
'   [x]   259  luaS_newudata
'
' Cross-module dependencies:
'   mGC.luaC_newobj/luaC_fix/iswhite/isdead/changewhite (translated)
'   mGC.luaC_fullgc (still a no-op placeholder; only affects growstrtab pressure)
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'===============================================================================
Option Explicit

' lstring.h:19  #define MEMERRMSG "not enough memory"
Private Const MEMERRMSG As String = "not enough memory"

' llimits.h:216-238. LUAI_MAXSHORTLEN, MINSTRTABSIZE, STRCACHE_N and
' STRCACHE_M are already declared in mConf (from luaconf/llimits); do not
' redeclare them here.

' lstring.c:28  #define MAXSTRTB cast_int(luaM_limitN(MAX_INT, TString*))
' MAX_SIZET / sizeof(TString*) = (2^32-1) / 4 = 1073741823, which is smaller
' than MAX_INT, so luaM_limitN returns that quotient.
Private Const MAXSTRTB As Long = 1073741823

'--- equality and hashing ------------------------------------------------------

' lstring.c:34  int luaS_eqlngstr (TString *a, TString *b)
Public Function luaS_eqlngstr(ByVal a As Long, ByVal b As Long) As Boolean
    Dim l As Long
    l = MemGetLong(a + TS_U)
    luaS_eqlngstr = (a = b) Or _
        ((l = MemGetLong(b + TS_U)) And _
         MemEqual(a + TS_CONTENTS, b + TS_CONTENTS, l))
End Function

' lstring.c:43  unsigned int luaS_hash (const char *str, size_t l,
'                                       unsigned int seed)
Public Function luaS_hash(ByVal str As Long, ByVal l As Long, ByVal seed As Long) As Long
    Dim h As Long
    h = seed Xor l                          ' h = seed ^ cast_uint(l)
    Do While l > 0
        l = l - 1
        h = h Xor AddW32(AddW32(U32Shl(h, 5), U32Shr(h, 2)), MemGetByte(str + l))
    Loop
    luaS_hash = h
End Function

' lstring.c:51  unsigned int luaS_hashlongstr (TString *ts)
Public Function luaS_hashlongstr(ByVal ts As Long) As Long
    Dim l As Long
    If MemGetByte(ts + TS_EXTRA) = 0 Then   ' no hash?
        l = MemGetLong(ts + TS_U)
        MemPutLong ts + TS_HASH, luaS_hash(ts + TS_CONTENTS, l, MemGetLong(ts + TS_HASH))
        MemPutByte ts + TS_EXTRA, 1         ' now it has its hash
    End If
    luaS_hashlongstr = MemGetLong(ts + TS_HASH)
End Function

'--- string table --------------------------------------------------------------

' lstring.c:62  static void tablerehash (TString **vect, int osize, int nsize)
Private Sub tablerehash(ByVal vect As Long, ByVal osize As Long, ByVal nsize As Long)
    Dim i As Long
    Dim p As Long
    Dim hnext As Long
    Dim h As Long

    For i = osize To nsize - 1              ' clear new elements
        MemPutLong vect + i * 4, 0
    Next i
    For i = 0 To osize - 1                  ' rehash old part of the array
        p = MemGetLong(vect + i * 4)
        MemPutLong vect + i * 4, 0
        Do While p <> 0                     ' for each string in the list
            hnext = MemGetLong(p + TS_U)    ' save next
            h = lmod(MemGetLong(p + TS_HASH), nsize)  ' new position
            MemPutLong p + TS_U, MemGetLong(vect + h * 4)  ' chain it
            MemPutLong vect + h * 4, p
            p = hnext
        Loop
    Next i
End Sub

' lstring.c:85  void luaS_resize (lua_State *L, int nsize)
Public Sub luaS_resize(ByVal L As Long, ByVal nsize As Long)
    Dim g As Long
    Dim tb As Long
    Dim osize As Long
    Dim newvect As Long

    g = G_(L)
    tb = g + GS_STRT
    osize = MemGetLong(tb + 8)              ' tb->size
    If nsize < osize Then                   ' shrinking table?
        tablerehash MemGetLong(tb), osize, nsize
    End If
    newvect = luaM_reallocvector(L, MemGetLong(tb), osize, nsize, 4)
    If newvect = 0 Then                     ' reallocation failed?
        If nsize < osize Then               ' was it shrinking?
            tablerehash MemGetLong(tb), nsize, osize  ' restore
        End If
        ' leave table as it was
    Else
        MemPutLong tb, newvect
        MemPutLong tb + 8, nsize
        If nsize > osize Then
            tablerehash newvect, osize, nsize
        End If
    End If
End Sub

' lstring.c:110  void luaS_clearcache (global_State *g)
Public Sub luaS_clearcache(ByVal g As Long)
    Dim i As Long
    Dim j As Long
    Dim p As Long
    Dim ts As Long

    For i = 0 To STRCACHE_N - 1
        For j = 0 To STRCACHE_M - 1
            p = g + GS_STRCACHE + i * GS_STRCACHE_STRIDE + j * 4
            ts = MemGetLong(p)
            If iswhite(ts) Then             ' will entry be collected?
                MemPutLong p, MemGetLong(g + GS_MEMERRMSG)
            End If
        Next j
    Next i
End Sub

' lstring.c:123  void luaS_init (lua_State *L)
Public Sub luaS_init(ByVal L As Long)
    Dim g As Long
    Dim tb As Long
    Dim i As Long
    Dim j As Long

    g = G_(L)
    tb = g + GS_STRT
    MemPutLong tb, luaM_newvector(L, MINSTRTABSIZE, 4)
    tablerehash MemGetLong(tb), 0, MINSTRTABSIZE   ' clear array
    MemPutLong tb + 8, MINSTRTABSIZE

    ' pre-create memory-error message
    MemPutLong g + GS_MEMERRMSG, luaS_newliteral(L, MEMERRMSG)
    luaC_fix L, MemGetLong(g + GS_MEMERRMSG)       ' never collect it

    For i = 0 To STRCACHE_N - 1             ' fill cache with valid strings
        For j = 0 To STRCACHE_M - 1
            MemPutLong g + GS_STRCACHE + i * GS_STRCACHE_STRIDE + j * 4, _
                       MemGetLong(g + GS_MEMERRMSG)
        Next j
    Next i
End Sub

'--- string creation -----------------------------------------------------------

' lstring.c:143  static TString *createstrobj (lua_State *L, size_t l, int tag,
'                                              unsigned int h)
Private Function createstrobj(ByVal L As Long, ByVal slen As Long, ByVal tag As Long, ByVal h As Long) As Long
    Dim ts As Long
    Dim totalsize As Long

    ' sizelstring(l) = offsetof(TString, contents) + (l + 1)
    totalsize = TS_CONTENTS + slen + 1
    ts = luaC_newobj(L, tag, totalsize)
    MemPutLong ts + TS_HASH, h
    MemPutByte ts + TS_EXTRA, 0
    MemPutByte ts + TS_CONTENTS + slen, 0  ' ending 0
    createstrobj = ts
End Function

' lstring.c:157  TString *luaS_createlngstrobj (lua_State *L, size_t l)
Public Function luaS_createlngstrobj(ByVal L As Long, ByVal slen As Long) As Long
    Dim ts As Long
    ts = createstrobj(L, slen, LUA_VLNGSTR, MemGetLong(G_(L) + GS_SEED))
    MemPutLong ts + TS_U, slen
    MemPutByte ts + TS_SHRLEN, &HFF         ' signals long string
    luaS_createlngstrobj = ts
End Function

' lstring.c:165  void luaS_remove (lua_State *L, TString *ts)
Public Sub luaS_remove(ByVal L As Long, ByVal ts As Long)
    Dim tb As Long
    Dim p As Long

    tb = G_(L) + GS_STRT
    ' TString **p = &tb->hash[lmod(ts->hash, tb->size)];
    p = MemGetLong(tb) + lmod(MemGetLong(ts + TS_HASH), MemGetLong(tb + 8)) * 4
    Do While MemGetLong(p) <> ts           ' find previous element
        p = MemGetLong(p) + TS_U           ' &(*p)->u.hnext
    Loop
    MemPutLong p, MemGetLong(MemGetLong(p) + TS_U)  ' remove from list
    MemPutLong tb + 4, MemGetLong(tb + 4) - 1
End Sub

' lstring.c:175  static void growstrtab (lua_State *L, stringtable *tb)
Private Sub growstrtab(ByVal L As Long, ByVal tb As Long)
    If MemGetLong(tb + 4) = MAX_INT Then   ' too many strings?
        luaC_fullgc L, 1                   ' try to free some...
        If MemGetLong(tb + 4) = MAX_INT Then
            luaM_error L                   ' cannot even create a message...
        End If
    End If
    If MemGetLong(tb + 8) <= MAXSTRTB \ 2 Then
        luaS_resize L, MemGetLong(tb + 8) * 2
    End If
End Sub

' lstring.c:189  static TString *internshrstr (lua_State *L, const char *str,
'                                               size_t l)
Private Function internshrstr(ByVal L As Long, ByVal str As Long, ByVal slen As Long) As Long
    Dim g As Long
    Dim tb As Long
    Dim h As Long
    Dim head As Long
    Dim ts As Long

    g = G_(L)
    tb = g + GS_STRT
    h = luaS_hash(str, slen, MemGetLong(g + GS_SEED))
    head = MemGetLong(tb) + lmod(h, MemGetLong(tb + 8)) * 4

    ts = MemGetLong(head)
    Do While ts <> 0
        If slen = MemGetByte(ts + TS_SHRLEN) And _
           MemEqual(str, ts + TS_CONTENTS, slen) Then
            ' found!
            If isdead(g, ts) Then          ' dead (but not collected yet)?
                changewhite ts             ' resurrect it
            End If
            internshrstr = ts
            Exit Function
        End If
        ts = MemGetLong(ts + TS_U)
    Loop

    ' else must create a new string
    If MemGetLong(tb + 4) >= MemGetLong(tb + 8) Then  ' need to grow?
        growstrtab L, tb
        head = MemGetLong(tb) + lmod(h, MemGetLong(tb + 8)) * 4
    End If
    ts = createstrobj(L, slen, LUA_VSHRSTR, h)
    MemPutByte ts + TS_SHRLEN, slen
    MemCopy ts + TS_CONTENTS, str, slen
    MemPutLong ts + TS_U, MemGetLong(head)
    MemPutLong head, ts
    MemPutLong tb + 4, MemGetLong(tb + 4) + 1
    internshrstr = ts
End Function

' lstring.c:222  TString *luaS_newlstr (lua_State *L, const char *str, size_t l)
Public Function luaS_newlstr(ByVal L As Long, ByVal str As Long, ByVal slen As Long) As Long
    Dim ts As Long
    If slen <= LUAI_MAXSHORTLEN Then       ' short string?
        luaS_newlstr = internshrstr(L, str, slen)
    Else
        If U32Cmp(slen, MAX_SIZE - TS_SIZE) >= 0 Then
            luaM_toobig L
        End If
        ts = luaS_createlngstrobj(L, slen)
        MemCopy ts + TS_CONTENTS, str, slen
        luaS_newlstr = ts
    End If
End Function

' lstring.h:28  #define luaS_newliteral(L, s) \
'                   (luaS_newlstr(L, "" s, (sizeof(s)/sizeof(char))-1))
Public Function luaS_newliteral(ByVal L As Long, ByVal s As String) As Long
    Dim p As Long
    p = AllocCStringA(s)
    luaS_newliteral = luaS_newlstr(L, p, Len(s))
    MemFree p
End Function

' lstring.c:242  TString *luaS_new (lua_State *L, const char *str)
Public Function luaS_new(ByVal L As Long, ByVal str As Long) As Long
    Dim i As Long
    Dim j As Long
    Dim p As Long
    Dim ts As Long

    i = U32Mod(str, STRCACHE_N)            ' point2uint(str) % STRCACHE_N
    p = G_(L) + GS_STRCACHE + i * GS_STRCACHE_STRIDE
    For j = 0 To STRCACHE_M - 1
        ts = MemGetLong(p + j * 4)
        If crt_strcmp(str, ts + TS_CONTENTS) = 0 Then  ' hit?
            luaS_new = ts
            Exit Function
        End If
    Next j
    ' normal route: move out last element, new element first
    For j = STRCACHE_M - 1 To 1 Step -1
        MemPutLong p + j * 4, MemGetLong(p + (j - 1) * 4)
    Next j
    ts = luaS_newlstr(L, str, crt_strlen(str))
    MemPutLong p, ts
    luaS_new = ts
End Function

' lstring.c:259  Udata *luaS_newudata (lua_State *L, size_t s, int nuvalue)
Public Function luaS_newudata(ByVal L As Long, ByVal s As Long, ByVal nuvalue As Long) As Long
    Dim u As Long
    Dim i As Long

    If U32Cmp(s, MAX_SIZE - udatamemoffset(nuvalue)) > 0 Then
        luaM_toobig L
    End If
    u = luaC_newobj(L, LUA_VUSERDATA, sizeudata(nuvalue, s))
    MemPutLong u + UD_LEN, s
    MemPutShort u + UD_NUVALUE, nuvalue
    MemPutLong u + UD_METATABLE, 0
    For i = 0 To nuvalue - 1
        setnilvalue u + UD_UV + i * UD_UV_SIZE
    Next i
    luaS_newudata = u
End Function
