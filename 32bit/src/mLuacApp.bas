Attribute VB_Name = "mLuacApp"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\luac.c (691 lines)
' Header : lua.h
' Role   : Standalone bytecode compiler (out of scope: separate EXE)
' Status : OUT OF SCOPE
'
' Do not rename this module: the translation ledger and the porting guide
' reference it by this name. Keep the C function names (VB6 is case-insensitive).
'
' Function checklist (source line, C name):
'   [ ]    42  fatal
'   [ ]    48  cannot
'   [ ]    54  usage
'   [ ]    76  doargs
'   [ ]   126  reader
'   [ ]   143  combine
'   [ ]   162  writer
'   [ ]   168  pmain
'   [ ]   196  main
'   [ ]   220  PrintString
'   [ ]   265  PrintType
'   [ ]   294  PrintConstant
'   [ ]   334  PrintCode
'   [ ]   668  PrintHeader
'   [ ]   688  PrintDebug
'   [ ]   716  PrintFunction
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'===============================================================================
Option Explicit

' (translation starts here)
