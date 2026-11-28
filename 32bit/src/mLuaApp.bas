Attribute VB_Name = "mLuaApp"
'===============================================================================
' Lua 5.4.8 -> Visual Basic 6 port
' Source : Library\lua-5.4.8\src\lua.c (583 lines)
' Header : lua.h
' Role   : Standalone interpreter (out of scope: separate EXE)
' Status : OUT OF SCOPE
'
' Do not rename this module: the translation ledger and the porting guide
' reference it by this name. Keep the C function names (VB6 is case-insensitive).
'
' Function checklist (source line, C name):
'   [ ]    45  setsignal
'   [ ]    63  lstop
'   [ ]    76  laction
'   [ ]    83  print_usage
'   [ ]   110  l_message
'   [ ]   120  report
'   [ ]   135  msghandler
'   [ ]   154  docall
'   [ ]   168  print_version
'   [ ]   184  createargtable
'   [ ]   196  dochunk
'   [ ]   202  dofile
'   [ ]   207  dostring
'   [ ]   217  dolibrary
'   [ ]   244  pushargs
'   [ ]   257  handle_script
'   [ ]   286  collectargs
'   [ ]   348  runargs
'   [ ]   374  handle_luainit
'   [ ]   469  get_prompt
'   [ ]   489  incomplete
'   [ ]   503  pushline
'   [ ]   528  addreturn
'   [ ]   546  multiline
'   [ ]   569  loadline
'   [ ]   585  l_print
'   [ ]   602  doREPL
'   [ ]   625  pmain
'
' Translation rules and type/offset conventions: docs\PORTING_GUIDE.md
'===============================================================================
Option Explicit

' (translation starts here)
