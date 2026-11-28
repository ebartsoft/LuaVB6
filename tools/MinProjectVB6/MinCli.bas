Attribute VB_Name = "MinCli"
Option Explicit

'===============================================================================
' Command line, console output and the .vbp browse dialog.
'===============================================================================

Private Declare Function AttachConsole Lib "kernel32" (ByVal dwProcessId As Long) As Long
Private Declare Function GetStdHandle Lib "kernel32" (ByVal nStdHandle As Long) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As Long, ByVal lpBuffer As Long, _
        ByVal nNumberOfBytesToWrite As Long, ByRef lpNumberOfBytesWritten As Long, _
        ByVal lpOverlapped As Long) As Long
Private Declare Sub ExitProcess Lib "kernel32" (ByVal uExitCode As Long)

Private Const STD_OUTPUT_HANDLE As Long = -11
Private Const STD_ERROR_HANDLE As Long = -12
Private Const ATTACH_PARENT_PROCESS As Long = -1

Private Type OPENFILENAME
    lStructSize As Long
    hwndOwner As Long
    hInstance As Long
    lpstrFilter As String
    lpstrCustomFilter As String
    nMaxCustFilter As Long
    nFilterIndex As Long
    lpstrFile As String
    nMaxFile As Long
    lpstrFileTitle As String
    nMaxFileTitle As Long
    lpstrInitialDir As String
    lpstrTitle As String
    flags As Long
    nFileOffset As Integer
    nFileExtension As Integer
    lpstrDefExt As String
    lCustData As Long
    lpfnHook As Long
    lpTemplateName As String
End Type

Private Declare Function GetOpenFileName Lib "comdlg32" Alias "GetOpenFileNameA" _
        (ByRef p As OPENFILENAME) As Long

Private Const OFN_FILEMUSTEXIST As Long = &H1000
Private Const OFN_PATHMUSTEXIST As Long = &H800

Private gConsole As Boolean

Public Sub RunCli(ByVal cmd As String)
    Dim args() As String
    Dim n As Long, i As Long
    Dim vbp As String, outVbp As String
    Dim strict As Boolean, force As Boolean, quiet As Boolean
    Dim code As Long
    Dim errMsg As String
    Dim a As String

    args = SplitArgs(cmd)
    n = UBound(args) + 1
    For i = 0 To n - 1
        a = args(i)
        If UCase$(a) = "/STRICT" Then
            strict = True
        ElseIf UCase$(a) = "/FORCE" Then
            force = True
        ElseIf UCase$(a) = "/QUIET" Then
            quiet = True
        ElseIf UCase$(a) = "/OUT" Then
            i = i + 1
            If i < n Then outVbp = args(i)
        ElseIf Left$(a, 1) = "/" Then
            CliErr "unknown option: " & a & vbCrLf
            ExitProcess 1
        ElseIf Len(vbp) = 0 Then
            vbp = a
        End If
    Next i

    If Len(vbp) = 0 Then
        CliErr "usage: MinProject.exe <project.vbp> [/out <path.vbp>] [/strict] [/force] [/quiet]" & vbCrLf
        ExitProcess 1
    End If

    InitConsole
    LogLine "cli: " & cmd
    LogLine "vbp: " & vbp
    LogLine "out: " & outVbp
    code = RunMinify(vbp, outVbp, strict, force, errMsg)
    If Len(errMsg) > 0 Then CliErr "error: " & errMsg & vbCrLf
    LogLine "exit: " & CStr(code)
    If Not quiet Or code <> 0 Then CliOut GetLogText() & vbCrLf

    Dim logPath As String
    Dim logErr As String
    If Len(outVbp) = 0 Then outVbp = DefaultOutVbp(vbp)
    logPath = DirName(outVbp) & "\minproject.log"
    WriteTextFile logPath, GetLogText() & vbCrLf, logErr

    ExitProcess code
End Sub

Private Sub InitConsole()
    gConsole = (AttachConsole(ATTACH_PARENT_PROCESS) <> 0)
End Sub

Private Sub CliOut(ByVal s As String)
    CliWrite STD_OUTPUT_HANDLE, s
End Sub

Private Sub CliErr(ByVal s As String)
    CliWrite STD_ERROR_HANDLE, s
End Sub

Private Sub CliWrite(ByVal which As Long, ByVal s As String)
    Dim b() As Byte
    Dim h As Long
    Dim wrote As Long

    If Not gConsole Then Exit Sub
    If Len(s) = 0 Then Exit Sub
    b = StrConv(s, vbFromUnicode)
    h = GetStdHandle(which)
    If h <> 0 And h <> -1 Then
        Call WriteFile(h, VarPtr(b(0)), UBound(b) + 1, wrote, 0)
    End If
End Sub

Public Function SplitArgs(ByVal s As String) As String()
    Dim out() As String
    Dim n As Long
    Dim i As Long
    Dim ch As String
    Dim cur As String
    Dim inQ As Boolean

    ReDim out(0 To 15)
    n = 0
    cur = ""
    inQ = False
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch = """" Then
            inQ = Not inQ
        ElseIf ch = " " And Not inQ Then
            If Len(cur) > 0 Then
                out(n) = cur
                n = n + 1
                cur = ""
                If n > UBound(out) Then ReDim Preserve out(0 To n + 15)
            End If
        Else
            cur = cur & ch
        End If
    Next i
    If Len(cur) > 0 Then
        out(n) = cur
        n = n + 1
    End If
    If n = 0 Then
        ReDim out(0 To 0)
        out(0) = ""
    Else
        ReDim Preserve out(0 To n - 1)
    End If
    SplitArgs = out
End Function

Public Function BrowseForVbp(ByVal hwnd As Long, ByVal initial As String) As String
    Dim ofn As OPENFILENAME
    Dim buf As String

    buf = String$(260, vbNullChar)
    If Len(initial) > 0 Then
        If Len(initial) < 260 Then Mid$(buf, 1, Len(initial)) = initial
    End If
    With ofn
        .lStructSize = Len(ofn)
        .hwndOwner = hwnd
        .lpstrFilter = "VB6 projects (*.vbp)" & vbNullChar & "*.vbp" & vbNullChar & _
                       "All files (*.*)" & vbNullChar & "*.*" & vbNullChar & vbNullChar
        .lpstrFile = buf
        .nMaxFile = 260
        .lpstrTitle = "Select a VB6 project"
        .flags = OFN_FILEMUSTEXIST Or OFN_PATHMUSTEXIST
    End With
    If GetOpenFileName(ofn) <> 0 Then
        BrowseForVbp = Left$(ofn.lpstrFile, InStr(ofn.lpstrFile, vbNullChar) - 1)
    End If
End Function
