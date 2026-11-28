Attribute VB_Name = "mCtype"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\lctype.c (64 lines)
' Header : lctype.h
' Role   : Lua's private character classification (not the C library one)
' Status : TRANSLATED
'
' lctype.c consists of the `luai_ctype_` table plus macros in lctype.h. The
' table is data, so it is reproduced byte for byte: LUA_CTYPE_HEX below holds
' the 257 entries (index -1..255) as hex pairs, in source order. CtypeInit
' expands it into luai_ctype_ at startup (VB6 has no static array
' initialisers). LUA_UCID is not defined in the reference build, so every
' byte >= 0x80 has property 0x00.
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'===============================================================================
Option Explicit

' Property bits (lctype.h:39-43)
Public Const ALPHABIT As Long = 0
Public Const DIGITBIT As Long = 1
Public Const PRINTBIT As Long = 2
Public Const SPACEBIT As Long = 3
Public Const XDIGITBIT As Long = 4

' luai_ctype.c:28  luai_ctype_[UCHAR_MAX + 2]
' Index i holds the property of character (i - 1); index 0 is EOZ (-1).
Private luai_ctype_(0 To 256) As Byte
Private m_ctypeReady As Boolean

Private Const LUA_CTYPE_HEX As String = _
    "0000000000000000000008080808080000000000000000000000000000000000000C04040404040404040404040404040416161616161616161616040404040404041515151515150505050505050505050505050505050505050505040404040504151515151515050505050505050505050505050505050505050504040404000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000"

' Expands LUA_CTYPE_HEX into luai_ctype_. Idempotent.
Public Sub CtypeInit()
    Dim i As Long
    For i = 0 To 256
        luai_ctype_(i) = CByte(Val("&H" & Mid$(LUA_CTYPE_HEX, i * 2 + 1, 2)))
    Next i
    m_ctypeReady = True
End Sub

' #define testprop(c,p) (luai_ctype_[(c)+1] & (p))
Private Function testprop(ByVal c As Long, ByVal p As Long) As Boolean
    If Not m_ctypeReady Then CtypeInit
    testprop = (luai_ctype_(c + 1) And p) <> 0
End Function

' #define MASK(B) (1 << (B))
Public Function MASK(ByVal b As Long) As Long
    MASK = Pow2(b)
End Function

' #define lislalpha(c) testprop(c, MASK(ALPHABIT))
Public Function lislalpha(ByVal c As Long) As Boolean
    lislalpha = testprop(c, MASK(ALPHABIT))
End Function

' #define lislalnum(c) testprop(c, (MASK(ALPHABIT) | MASK(DIGITBIT)))
Public Function lislalnum(ByVal c As Long) As Boolean
    lislalnum = testprop(c, MASK(ALPHABIT) Or MASK(DIGITBIT))
End Function

' #define lisdigit(c) testprop(c, MASK(DIGITBIT))
Public Function lisdigit(ByVal c As Long) As Boolean
    lisdigit = testprop(c, MASK(DIGITBIT))
End Function

' #define lisspace(c) testprop(c, MASK(SPACEBIT))
Public Function lisspace(ByVal c As Long) As Boolean
    lisspace = testprop(c, MASK(SPACEBIT))
End Function

' #define lisprint(c) testprop(c, MASK(PRINTBIT))
Public Function lisprint(ByVal c As Long) As Boolean
    lisprint = testprop(c, MASK(PRINTBIT))
End Function

' #define lisxdigit(c) testprop(c, MASK(XDIGITBIT))
Public Function lisxdigit(ByVal c As Long) As Boolean
    lisxdigit = testprop(c, MASK(XDIGITBIT))
End Function

' #define ltolower(c) \
'   check_exp(('A' <= (c) && (c) <= 'Z') || (c) == ((c) | ('A' ^ 'a')), \
'             (c) | ('A' ^ 'a'))
' 'A' ^ 'a' == 32. check_exp is an assertion, compiled out in release builds.
Public Function ltolower(ByVal c As Long) As Long
    ltolower = c Or 32
End Function
