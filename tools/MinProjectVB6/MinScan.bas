Attribute VB_Name = "MinScan"
Option Explicit

'===============================================================================
' Module scanner for the min-project generator.
'
' It extracts module-level declarations, options, conditional-compilation
' constants and the first procedure boundary. Only a line scanner is needed:
' VB6 declarations live at column 1 and procedure bodies are skipped.
'===============================================================================

Public Type MinSym
    Name As String
    Key As String
    Kind As Long          ' 1 proc, 2 var, 3 const, 4 declare, 5 type, 6 enum
    Vis As Long           ' 0 private, 1 public
    ModIdx As Long
    LineNo As Long
    ContEnd As Long
    MultiName As Boolean
    DeclNorm As String
End Type

Public Type MinConst
    Name As String
    Key As String
    ValueNorm As String
    ModIdx As Long
    LineNo As Long
End Type

Public Type MinRename
    ModIdx As Long
    OldKey As String
    NewName As String
End Type

Public gModCount As Long
Public gModName() As String
Public gModRel() As String
Public gModPath() As String
Public gModLineCount() As Long
Public gModLines() As String
Public gModDrop() As Boolean
Public gModFirstProc() As Long
Public gModCondAtFirstProc() As Long
Public gModOptExplicit() As Boolean
Public gModOptBase() As Long
Public gModOptCompare() As Long
Public gModOptPrivate() As Long
Public gModHasDefType() As Boolean

Public gSyms() As MinSym
Public gSymCount As Long
Public gConsts() As MinConst
Public gConstCount As Long
Public gRens() As MinRename
Public gRenCount As Long

Public Sub ScanAllModules()
    Dim m As Long

    gSymCount = 0
    gConstCount = 0
    ReDim gSyms(0 To 255)
    ReDim gConsts(0 To 63)
    For m = 0 To gModCount - 1
        ScanModule m
    Next m
End Sub

Private Sub ScanModule(ByVal m As Long)
    Dim i As Long, j As Long
    Dim raw As String, code As String, s As String
    Dim condDepth As Long
    Dim inProc As Boolean, inType As Boolean
    Dim firstProc As Long
    Dim contEnd As Long
    Dim declText As String
    Dim norm As String
    Dim kind As Long, vis As Long
    Dim nm As String

    condDepth = 0
    inProc = False
    inType = False
    firstProc = 0
    gModCondAtFirstProc(m) = 0

    i = 1
    Do While i <= gModLineCount(m)
        raw = gModLines(m, i)
        s = Trim$(raw)

        If Left$(s, 1) = "#" Then
            If StartsWithToken(s, "#IF") Then
                condDepth = condDepth + 1
            ElseIf StartsWithToken(s, "#ENDIF") Or StartsWithToken(s, "#END IF") Then
                condDepth = condDepth - 1
                If condDepth < 0 Then
                    AddConflict ModRef(m, i) & ": unbalanced #End If"
                    condDepth = 0
                End If
            ElseIf StartsWithToken(s, "#CONST") Then
                If condDepth > 0 Then
                    AddConflict ModRef(m, i) & ": #Const inside a conditional block"
                Else
                    ParseConstLine m, i, s
                End If
            End If
            i = i + 1
        ElseIf inProc Then
            code = Trim$(StripCode(raw))
            If IsEndProc(code) Then inProc = False
            i = i + 1
        ElseIf inType Then
            code = Trim$(StripCode(raw))
            If IsEndType(code) Then inType = False
            i = i + 1
        Else
            code = Trim$(StripCode(raw))
            If Len(code) = 0 Then
                i = i + 1
            ElseIf ParseOptionLine(m, code) Then
                i = i + 1
            ElseIf IsDefTypeLine(code) Then
                gModHasDefType(m) = True
                i = i + 1
            Else
                contEnd = i
                Do While EndsWithCont(StripCode(gModLines(m, contEnd)))
                    contEnd = contEnd + 1
                    If contEnd > gModLineCount(m) Then Exit Do
                Loop
                declText = ""
                For j = i To contEnd
                    If Len(declText) > 0 Then declText = declText & " "
                    declText = declText & gModLines(m, j)
                Next j
                norm = NormalizeDecl(declText)
                If ParseDeclLine(m, i, contEnd, code, norm, kind, vis, nm) Then
                    If kind = 1 And firstProc = 0 Then
                        firstProc = i
                        gModCondAtFirstProc(m) = condDepth
                    End If
                    If kind = 1 Then inProc = True
                    If kind = 5 Or kind = 6 Then inType = True
                End If
                i = contEnd + 1
            End If
        End If
    Loop

    gModFirstProc(m) = firstProc
    If condDepth <> 0 Then
        AddConflict ModRef(m, gModLineCount(m)) & ": unbalanced #If"
    End If
End Sub

Private Function ParseDeclLine(ByVal m As Long, ByVal lineNo As Long, ByVal contEnd As Long, _
                               ByVal code As String, ByVal norm As String, _
                               ByRef outKind As Long, ByRef outVis As Long, _
                               ByRef outName As String) As Boolean
    Dim s As String, kw As String
    Dim vis As Long
    Dim nm As String
    Dim names() As String
    Dim nCount As Long
    Dim i As Long

    s = Trim$(code)
    vis = -1
    kw = PeekWord(s)
    If kw = "PUBLIC" Or kw = "GLOBAL" Or kw = "FRIEND" Then
        vis = 1
        s = Trim$(Mid$(s, Len(kw) + 1))
    ElseIf kw = "PRIVATE" Then
        vis = 0
        s = Trim$(Mid$(s, Len(kw) + 1))
    End If

    kw = PeekWord(s)
    If kw = "DECLARE" Then
        s = Trim$(Mid$(s, Len(kw) + 1))
        If PeekWord(s) = "PTRSAFE" Then s = Trim$(Mid$(s, 8))
        kw = PeekWord(s)
        If kw <> "SUB" And kw <> "FUNCTION" Then Exit Function
        nm = PeekIdent(Mid$(s, Len(kw) + 1))
        If Len(nm) = 0 Then Exit Function
        If vis < 0 Then vis = 1
        AddSym nm, 4, vis, m, lineNo, contEnd, False, norm
        outKind = 4: outVis = vis: outName = nm
        ParseDeclLine = True
        Exit Function
    End If

    If kw = "SUB" Or kw = "FUNCTION" Then
        nm = PeekIdent(Mid$(s, Len(kw) + 1))
        If Len(nm) = 0 Then Exit Function
        If vis < 0 Then vis = 1
        AddSym nm, 1, vis, m, lineNo, contEnd, False, norm
        outKind = 1: outVis = vis: outName = nm
        ParseDeclLine = True
        Exit Function
    End If

    If kw = "PROPERTY" Then
        s = Trim$(Mid$(s, Len(kw) + 1))
        kw = PeekWord(s)
        If kw = "GET" Or kw = "LET" Or kw = "SET" Then
            s = Trim$(Mid$(s, Len(kw) + 1))
        End If
        nm = PeekIdent(s)
        If Len(nm) = 0 Then Exit Function
        If vis < 0 Then vis = 1
        AddSym nm, 1, vis, m, lineNo, contEnd, False, norm
        outKind = 1: outVis = vis: outName = nm
        ParseDeclLine = True
        Exit Function
    End If

    If kw = "TYPE" Then
        nm = PeekIdent(Mid$(s, Len(kw) + 1))
        If Len(nm) = 0 Then Exit Function
        If vis < 0 Then vis = 1
        AddSym nm, 5, vis, m, lineNo, contEnd, False, norm
        outKind = 5: outVis = vis: outName = nm
        ParseDeclLine = True
        Exit Function
    End If

    If kw = "ENUM" Then
        nm = PeekIdent(Mid$(s, Len(kw) + 1))
        If Len(nm) = 0 Then Exit Function
        If vis < 0 Then vis = 1
        AddSym nm, 6, vis, m, lineNo, contEnd, False, norm
        outKind = 6: outVis = vis: outName = nm
        ParseDeclLine = True
        Exit Function
    End If

    If kw = "CONST" Then
        s = Trim$(Mid$(s, Len(kw) + 1))
        If vis < 0 Then vis = 0
        ParseNameList s, names, nCount
        For i = 0 To nCount - 1
            AddSym names(i), 3, vis, m, lineNo, contEnd, (nCount > 1), _
                   norm & "|" & UCase$(names(i))
        Next i
        If nCount > 0 Then
            outKind = 3: outVis = vis: outName = names(0)
            ParseDeclLine = True
        End If
        Exit Function
    End If

    If kw = "DIM" Or kw = "STATIC" Then
        s = Trim$(Mid$(s, Len(kw) + 1))
        If vis < 0 Then vis = 0
        ParseNameList s, names, nCount
        For i = 0 To nCount - 1
            AddSym names(i), 2, vis, m, lineNo, contEnd, (nCount > 1), _
                   norm & "|" & UCase$(names(i))
        Next i
        If nCount > 0 Then
            outKind = 2: outVis = vis: outName = names(0)
            ParseDeclLine = True
        End If
        Exit Function
    End If

    ' Private/Public/Global variable: "Private x As Long"
    If vis >= 0 Then
        ParseNameList s, names, nCount
        For i = 0 To nCount - 1
            AddSym names(i), 2, vis, m, lineNo, contEnd, (nCount > 1), _
                   norm & "|" & UCase$(names(i))
        Next i
        If nCount > 0 Then
            outKind = 2: outVis = vis: outName = names(0)
            ParseDeclLine = True
        End If
    End If
End Function

Private Sub ParseNameList(ByVal s As String, ByRef names() As String, ByRef nCount As Long)
    Dim list() As String
    Dim n As Long, i As Long, depth As Long
    Dim ch As String, cur As String, nm As String

    ReDim list(0 To 15)
    n = 0
    cur = ""
    depth = 0
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch = "(" Then depth = depth + 1
        If ch = ")" Then
            If depth > 0 Then depth = depth - 1
        End If
        If ch = "," And depth = 0 Then
            If n > UBound(list) Then ReDim Preserve list(0 To n + 15)
            list(n) = cur
            n = n + 1
            cur = ""
        Else
            cur = cur & ch
        End If
    Next i
    If n > UBound(list) Then ReDim Preserve list(0 To n + 15)
    list(n) = cur
    n = n + 1

    ReDim names(0 To n - 1)
    nCount = 0
    For i = 0 To n - 1
        nm = PeekIdent(list(i))
        If Len(nm) > 0 Then
            names(nCount) = nm
            nCount = nCount + 1
        End If
    Next i
    If nCount = 0 Then ReDim names(0 To 0)
End Sub

Private Sub ParseConstLine(ByVal m As Long, ByVal lineNo As Long, ByVal s As String)
    Dim rest As String, nm As String
    Dim p As Long

    rest = Trim$(Mid$(s, Len("#CONST") + 1))
    nm = PeekIdent(rest)
    If Len(nm) = 0 Then Exit Sub
    p = InStr(rest, "=")
    If p = 0 Then Exit Sub

    If gConstCount > UBound(gConsts) Then ReDim Preserve gConsts(0 To gConstCount + 63)
    gConsts(gConstCount).Name = nm
    gConsts(gConstCount).Key = UCase$(nm)
    gConsts(gConstCount).ValueNorm = NormalizeDecl(Mid$(rest, p + 1))
    gConsts(gConstCount).ModIdx = m
    gConsts(gConstCount).LineNo = lineNo
    gConstCount = gConstCount + 1
End Sub

Private Sub AddSym(ByVal nm As String, ByVal kind As Long, ByVal vis As Long, _
                   ByVal m As Long, ByVal lineNo As Long, ByVal contEnd As Long, _
                   ByVal multi As Boolean, ByVal declNorm As String)
    If gSymCount > UBound(gSyms) Then ReDim Preserve gSyms(0 To gSymCount + 255)
    With gSyms(gSymCount)
        .Name = nm
        .Key = UCase$(nm)
        .Kind = kind
        .Vis = vis
        .ModIdx = m
        .LineNo = lineNo
        .ContEnd = contEnd
        .MultiName = multi
        .DeclNorm = declNorm
    End With
    gSymCount = gSymCount + 1
End Sub

Private Function ParseOptionLine(ByVal m As Long, ByVal code As String) As Boolean
    Dim u As String

    u = UCase$(Trim$(code))
    If InStr(u, "OPTION EXPLICIT") = 1 Then
        gModOptExplicit(m) = True
        ParseOptionLine = True
    ElseIf InStr(u, "OPTION BASE") = 1 Then
        If InStr(u, "1") > 0 Then gModOptBase(m) = 1 Else gModOptBase(m) = 0
        ParseOptionLine = True
    ElseIf InStr(u, "OPTION COMPARE") = 1 Then
        If InStr(u, "TEXT") > 0 Then gModOptCompare(m) = 1 Else gModOptCompare(m) = 0
        ParseOptionLine = True
    ElseIf InStr(u, "OPTION PRIVATE MODULE") = 1 Then
        gModOptPrivate(m) = 1
        ParseOptionLine = True
    End If
End Function

Private Function IsDefTypeLine(ByVal code As String) As Boolean
    Dim w As String

    w = PeekWord(code)
    Select Case w
        Case "DEFINT", "DEFLNG", "DEFSTR", "DEFBOOL", "DEFBYTE", "DEFCUR", _
             "DEFDATE", "DEFDBL", "DEFDEC", "DEFOBJ", "DEFSNG", "DEFVAR"
            IsDefTypeLine = True
    End Select
End Function

Private Function IsEndProc(ByVal code As String) As Boolean
    Dim u As String

    u = UCase$(Trim$(code))
    IsEndProc = StartsWithToken(u, "END SUB") Or StartsWithToken(u, "END FUNCTION") _
                Or StartsWithToken(u, "END PROPERTY")
End Function

Private Function IsEndType(ByVal code As String) As Boolean
    Dim u As String

    u = UCase$(Trim$(code))
    IsEndType = StartsWithToken(u, "END TYPE") Or StartsWithToken(u, "END ENUM")
End Function

Public Function StripCode(ByVal srcLine As String) As String
    Dim out As String
    Dim inQuote As Boolean
    Dim i As Long
    Dim ch As String

    inQuote = False
    i = 1
    Do While i <= Len(srcLine)
        ch = Mid$(srcLine, i, 1)
        If inQuote Then
            If ch = """" Then
                If i < Len(srcLine) Then
                    If Mid$(srcLine, i + 1, 1) = """" Then
                        out = out & "  "
                        i = i + 2
                    Else
                        inQuote = False
                        out = out & " "
                        i = i + 1
                    End If
                Else
                    inQuote = False
                    out = out & " "
                    i = i + 1
                End If
            Else
                out = out & " "
                i = i + 1
            End If
        Else
            If ch = """" Then
                inQuote = True
                out = out & " "
                i = i + 1
            ElseIf ch = "'" Then
                out = out & String$(Len(srcLine) - i + 1, " ")
                Exit Do
            Else
                out = out & ch
                i = i + 1
            End If
        End If
    Loop
    StripCode = out
End Function

Private Function EndsWithCont(ByVal code As String) As Boolean
    code = RTrim$(code)
    EndsWithCont = (Len(code) > 0 And Right$(code, 1) = "_")
End Function

Public Function NormalizeDecl(ByVal s As String) As String
    Dim out As String
    Dim i As Long
    Dim ch As String

    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch <> " " And ch <> vbTab And ch <> vbCr And ch <> vbLf Then
            out = out & UCase$(ch)
        End If
    Next i
    NormalizeDecl = out
End Function

Public Function PeekWord(ByVal s As String) As String
    Dim i As Long
    Dim ch As String
    Dim w As String

    s = LTrim$(s)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If IsIdentChar(ch) Then
            w = w & ch
        Else
            Exit For
        End If
    Next i
    PeekWord = UCase$(w)
End Function

Public Function PeekIdent(ByVal s As String) As String
    Dim i As Long
    Dim ch As String
    Dim w As String

    s = LTrim$(s)
    If Len(s) = 0 Then Exit Function
    If Not IsIdentStart(Left$(s, 1)) Then Exit Function
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If IsIdentChar(ch) Then
            w = w & ch
        Else
            Exit For
        End If
    Next i
    PeekIdent = w
End Function

Public Function IsIdentStart(ByVal ch As String) As Boolean
    IsIdentStart = (ch >= "A" And ch <= "Z") Or (ch >= "a" And ch <= "z") Or ch = "_"
End Function

Public Function IsIdentChar(ByVal ch As String) As Boolean
    IsIdentChar = IsIdentStart(ch) Or (ch >= "0" And ch <= "9")
End Function

Public Function StartsWithToken(ByVal s As String, ByVal token As String) As Boolean
    Dim u As String, t As String
    Dim n As Long

    u = UCase$(LTrim$(s))
    t = UCase$(token)
    n = Len(t)
    If Len(u) < n Then Exit Function
    If Left$(u, n) <> t Then Exit Function
    If Len(u) > n Then
        If IsIdentChar(Mid$(u, n + 1, 1)) Then Exit Function
    End If
    StartsWithToken = True
End Function

Public Function ModRef(ByVal m As Long, ByVal lineNo As Long) As String
    ModRef = gModName(m) & ":" & CStr(lineNo)
End Function
