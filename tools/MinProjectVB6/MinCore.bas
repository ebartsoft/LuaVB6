Attribute VB_Name = "MinCore"
Option Explicit

'===============================================================================
' Merge engine for the min-project generator.
'
' The generated module keeps the original module order: every declaration is
' emitted before the first procedure, then the procedure bodies. Private
' declarations that collide are renamed inside their owning module, which is
' safe because Private names are not reachable from other modules.
'===============================================================================

Public gLog() As String
Public gLogCount As Long
Public gHasConflict As Boolean
Public gOutLines() As String
Public gOutCount As Long
Public gStartupMain As Boolean
Public gEmitBase As Boolean
Public gBaseVal As Long
Public gEmitCompare As Boolean
Public gCompareVal As Long
Public gEmitPrivate As Boolean
Public gConstDrop() As Boolean

Private gLogReady As Boolean
Private gUsed() As String
Private gUsedCount As Long

Public Sub ResetLog()
    gLogCount = 0
    ReDim gLog(0 To 255)
    gLogReady = True
    gHasConflict = False
End Sub

Public Sub LogLine(ByVal s As String)
    If Not gLogReady Then ResetLog
    If gLogCount > UBound(gLog) Then ReDim Preserve gLog(0 To gLogCount + 255)
    gLog(gLogCount) = s
    gLogCount = gLogCount + 1
End Sub

Public Sub AddConflict(ByVal s As String)
    gHasConflict = True
    LogLine "CONFLICT: " & s
End Sub

Public Function GetLogText() As String
    If gLogCount = 0 Then Exit Function
    ReDim Preserve gLog(0 To gLogCount - 1)
    GetLogText = Join(gLog, vbCrLf)
End Function

Public Function DefaultOutVbp(ByVal vbpPath As String) As String
    Dim base As String

    base = StripExt(BaseName(vbpPath))
    If Len(base) > 4 Then
        If UCase$(Right$(base, 4)) = "_MIN" Then base = Left$(base, Len(base) - 4)
    End If
    DefaultOutVbp = DirName(vbpPath) & "\" & base & "_min.vbp"
End Function

Public Function BasPathFor(ByVal outVbp As String) As String
    Dim cb As String

    cb = StripExt(BaseName(outVbp))
    BasPathFor = DirName(outVbp) & "\m" & SanitizeIdent(cb) & ".bas"
End Function

Public Function RunMinify(ByVal vbpPath As String, ByVal outVbp As String, _
                          ByVal strict As Boolean, ByVal force As Boolean, _
                          ByRef errMsg As String) As Long
    Dim vbpLines() As String
    Dim modName() As String
    Dim modRel() As String
    Dim basLine() As Long
    Dim n As Long
    Dim text As String
    Dim i As Long, m As Long
    Dim combinedName As String
    Dim combinedBase As String
    Dim outBas As String
    Dim maxLines As Long
    Dim texts() As String

    ResetLog
    errMsg = ""
    gStartupMain = False
    gEmitBase = False
    gEmitCompare = False
    gEmitPrivate = False
    ReDim gRens(0 To 63)
    gRenCount = 0

    If Not FileExists(vbpPath) Then
        errMsg = "project not found: " & vbpPath
        RunMinify = 1
        Exit Function
    End If
    If Len(outVbp) = 0 Then outVbp = DefaultOutVbp(vbpPath)
    If Not SameFolder(DirName(vbpPath), DirName(outVbp)) Then
        errMsg = "output must be in the same folder as the source project"
        RunMinify = 1
        Exit Function
    End If

    errMsg = ""
    text = ReadTextFile(vbpPath, errMsg)
    If Len(errMsg) > 0 Then
        RunMinify = 1
        Exit Function
    End If
    vbpLines = SplitLines(text)

    n = 0
    ReDim modName(0 To 15)
    ReDim modRel(0 To 15)
    ReDim basLine(0 To 15)
    For i = 0 To UBound(vbpLines)
        Dim nm As String, rel As String
        If InStr(UCase$(vbpLines(i)), "STARTUP=") = 1 Then
            If InStr(UCase$(vbpLines(i)), "SUB MAIN") > 0 Then gStartupMain = True
        End If
        If ParseModuleLine(vbpLines(i), nm, rel) Then
            If HasExt(rel, ".bas") Then
                If n > UBound(modName) Then
                    ReDim Preserve modName(0 To n + 15)
                    ReDim Preserve modRel(0 To n + 15)
                    ReDim Preserve basLine(0 To n + 15)
                End If
                modName(n) = nm
                modRel(n) = rel
                basLine(n) = i
                n = n + 1
            End If
        End If
    Next i

    If n = 0 Then
        AddConflict "no .bas modules found in " & BaseName(vbpPath)
        RunMinify = 2
        Exit Function
    End If

    gModCount = n
    ReDim gModName(0 To n - 1)
    ReDim gModRel(0 To n - 1)
    ReDim gModPath(0 To n - 1)
    ReDim gModLineCount(0 To n - 1)
    ReDim gModFirstProc(0 To n - 1)
    ReDim gModCondAtFirstProc(0 To n - 1)
    ReDim gModOptExplicit(0 To n - 1)
    ReDim gModOptBase(0 To n - 1)
    ReDim gModOptCompare(0 To n - 1)
    ReDim gModOptPrivate(0 To n - 1)
    ReDim gModHasDefType(0 To n - 1)

    ReDim texts(0 To n - 1)
    maxLines = 0
    For m = 0 To n - 1
        gModName(m) = modName(m)
        gModRel(m) = modRel(m)
        gModPath(m) = CombinePath(DirName(vbpPath), modRel(m))
        gModOptBase(m) = -1
        gModOptCompare(m) = -1
        gModOptPrivate(m) = -1
        If Not FileExists(gModPath(m)) Then
            AddConflict "missing module: " & gModPath(m)
        Else
            errMsg = ""
            texts(m) = ReadTextFile(gModPath(m), errMsg)
            If Len(errMsg) > 0 Then
                AddConflict errMsg
            Else
                Dim ls() As String
                ls = SplitLines(texts(m))
                gModLineCount(m) = UBound(ls) + 1
                If gModLineCount(m) > maxLines Then maxLines = gModLineCount(m)
            End If
        End If
    Next m
    If gHasConflict Then
        RunMinify = 2
        Exit Function
    End If
    If maxLines = 0 Then maxLines = 1
    ReDim gModLines(0 To n - 1, 0 To maxLines)
    ReDim gModDrop(0 To n - 1, 0 To maxLines)
    For m = 0 To n - 1
        If gModLineCount(m) > 0 Then
            Dim ls2() As String
            ls2 = SplitLines(texts(m))
            For i = 0 To UBound(ls2)
                gModLines(m, i + 1) = ls2(i)
            Next i
        End If
    Next m

    ScanAllModules
    If gHasConflict Then
        RunMinify = 2
        Exit Function
    End If

    CheckOptions
    CheckConsts
    If gHasConflict Then
        RunMinify = 2
        Exit Function
    End If

    InitUsed
    ResolveSymbols strict
    If gHasConflict Then
        RunMinify = 2
        Exit Function
    End If

    combinedBase = StripExt(BaseName(outVbp))
    combinedName = "m" & SanitizeIdent(combinedBase)
    outBas = BasPathFor(outVbp)

    BuildOutput combinedName
    If gHasConflict Then
        RunMinify = 2
        Exit Function
    End If

    If Not force Then
        If FileExists(outVbp) Or FileExists(outBas) Then
            AddConflict "output exists: " & BaseName(outVbp) & " (use /force)"
            RunMinify = 2
            Exit Function
        End If
    Else
        If FileExists(outVbp) Then
            errMsg = ""
            If Not BackupFile(outVbp, errMsg) Then AddConflict errMsg
        End If
        If FileExists(outBas) Then
            errMsg = ""
            If Not BackupFile(outBas, errMsg) Then AddConflict errMsg
        End If
    End If
    If gHasConflict Then
        RunMinify = 2
        Exit Function
    End If

    errMsg = ""
    If Not WriteTextFile(outBas, Join(gOutLines, vbCrLf) & vbCrLf, errMsg) Then
        RunMinify = 1
        Exit Function
    End If
    LogLine "wrote " & outBas

    errMsg = ""
    If Not WriteVbp(vbpLines, combinedName, combinedBase, outBas, outVbp, errMsg) Then
        RunMinify = 1
        Exit Function
    End If
    LogLine "wrote " & outVbp
    LogLine "modules: " & CStr(n)

    RunMinify = 0
End Function

Private Sub CheckOptions()
    Dim m As Long
    Dim v As Long
    Dim allExp As Boolean
    Dim baseVal As Long, baseSet As Boolean, baseSeen As Boolean
    Dim cmpVal As Long, cmpSet As Boolean, cmpSeen As Boolean
    Dim privAll As Boolean, privAny As Boolean

    allExp = True
    baseSet = False: baseVal = 0: baseSeen = False
    cmpSet = False: cmpVal = 0: cmpSeen = False
    privAll = True: privAny = False

    For m = 0 To gModCount - 1
        If Not gModOptExplicit(m) Then allExp = False
        If gModHasDefType(m) Then
            AddConflict gModName(m) & ": DefType statements are module-scoped"
        End If

        v = gModOptBase(m)
        If v >= 0 Then baseSeen = True Else v = 0
        If Not baseSet Then
            baseVal = v: baseSet = True
        ElseIf v <> baseVal Then
            AddConflict "Option Base differs between modules"
        End If

        v = gModOptCompare(m)
        If v >= 0 Then cmpSeen = True Else v = 0
        If Not cmpSet Then
            cmpVal = v: cmpSet = True
        ElseIf v <> cmpVal Then
            AddConflict "Option Compare differs between modules"
        End If

        If gModOptPrivate(m) = 1 Then
            privAny = True
        Else
            privAll = False
        End If
    Next m

    If Not allExp Then
        AddConflict "every module must use Option Explicit"
    End If
    If privAny And Not privAll Then
        AddConflict "Option Private Module is used in some modules only"
    End If

    gEmitBase = baseSeen And Not gHasConflict
    gBaseVal = baseVal
    gEmitCompare = cmpSeen And Not gHasConflict
    gCompareVal = cmpVal
    gEmitPrivate = privAll And privAny And Not gHasConflict
End Sub

Private Sub CheckConsts()
    Dim i As Long, j As Long, m As Long, k As Long

    ReDim gConstDrop(0 To gConstCount)
    For i = 0 To gConstCount - 1
        For j = i + 1 To gConstCount - 1
            If gConsts(i).Key = gConsts(j).Key Then
                If gConsts(i).ValueNorm <> gConsts(j).ValueNorm Then
                    AddConflict "#Const " & gConsts(i).Name & " differs between " & _
                                gModName(gConsts(i).ModIdx) & " and " & gModName(gConsts(j).ModIdx)
                Else
                    gConstDrop(j) = True
                End If
            End If
        Next j
    Next i

    For i = 0 To gConstCount - 1
        For m = 0 To gModCount - 1
            If m <> gConsts(i).ModIdx Then
                For k = 1 To gModLineCount(m)
                    If LineUsesConst(gModLines(m, k), gConsts(i).Key) Then
                        AddConflict "#Const " & gConsts(i).Name & " is used in " & gModName(m)
                    End If
                Next k
            End If
        Next m
    Next i
End Sub

Private Function LineUsesConst(ByVal srcLine As String, ByVal key As String) As Boolean
    Dim s As String

    s = Trim$(srcLine)
    If Left$(s, 1) <> "#" Then Exit Function
    s = UCase$(s)
    If InStr(s, key) = 0 Then Exit Function
    LineUsesConst = WordContains(s, key)
End Function

Private Function WordContains(ByVal s As String, ByVal key As String) As Boolean
    Dim p As Long, n As Long

    n = Len(key)
    p = 1
    Do
        p = InStr(p, s, key)
        If p = 0 Then Exit Function
        If p = 1 Then
            If Len(s) = n Then WordContains = True: Exit Function
            If Not IsIdentChar(Mid$(s, p + n, 1)) Then WordContains = True: Exit Function
        Else
            If Not IsIdentChar(Mid$(s, p - 1, 1)) Then
                If Len(s) = p + n - 1 Then WordContains = True: Exit Function
                If Not IsIdentChar(Mid$(s, p + n, 1)) Then WordContains = True: Exit Function
            End If
        End If
        p = p + 1
    Loop
End Function

Private Sub InitUsed()
    Dim i As Long

    gUsedCount = 0
    ReDim gUsed(0 To gSymCount + 255)
    For i = 0 To gSymCount - 1
        AddUsed gSyms(i).Key
    Next i
End Sub

Private Sub AddUsed(ByVal key As String)
    If gUsedCount > UBound(gUsed) Then ReDim Preserve gUsed(0 To gUsedCount + 255)
    gUsed(gUsedCount) = UCase$(key)
    gUsedCount = gUsedCount + 1
End Sub

Private Function NameUsed(ByVal nm As String) As Boolean
    Dim i As Long
    Dim u As String

    u = UCase$(nm)
    For i = 0 To gUsedCount - 1
        If gUsed(i) = u Then
            NameUsed = True
            Exit Function
        End If
    Next i
End Function

Private Sub ResolveSymbols(ByVal strict As Boolean)
    Dim done() As Boolean
    Dim i As Long, j As Long
    Dim group() As Long
    Dim gc As Long

    ReDim done(0 To gSymCount)

    For i = 0 To gSymCount - 1
        If Not done(i) Then
            gc = 0
            ReDim group(0 To 15)
            For j = i To gSymCount - 1
                If Not done(j) Then
                    If gSyms(j).Key = gSyms(i).Key Then
                        If gc > UBound(group) Then ReDim Preserve group(0 To gc + 15)
                        group(gc) = j
                        gc = gc + 1
                        done(j) = True
                    End If
                End If
            Next j
            If gc > 1 Then ProcessGroup group, gc, strict
        End If
    Next i
End Sub

Private Sub ProcessGroup(ByRef group() As Long, ByVal gc As Long, ByVal strict As Boolean)
    Dim k As Long
    Dim pubCount As Long
    Dim firstKind As Long
    Dim allSame As Boolean
    Dim visAll As Long
    Dim modSeen() As Boolean
    Dim modHits() As Long
    Dim distinctMods As Long
    Dim multiMod As Boolean
    Dim mm As Long

    ' A single module may declare the same name in different #If branches.
    ' Those are alternatives, not a collision, and must not be renamed or
    ' dropped. Only cross-module groups need resolution.
    ReDim modSeen(0 To gModCount - 1)
    ReDim modHits(0 To gModCount - 1)
    For k = 0 To gc - 1
        mm = gSyms(group(k)).ModIdx
        If Not modSeen(mm) Then
            modSeen(mm) = True
            distinctMods = distinctMods + 1
        End If
        modHits(mm) = modHits(mm) + 1
    Next k
    If distinctMods = 1 Then Exit Sub
    For k = 0 To gModCount - 1
        If modHits(k) > 1 Then multiMod = True
    Next k
    If multiMod Then
        AddConflict "conditional declaration of '" & gSyms(group(0)).Name & "' spans modules"
        Exit Sub
    End If

    firstKind = gSyms(group(0)).Kind
    visAll = gSyms(group(0)).Vis
    allSame = True
    For k = 0 To gc - 1
        If gSyms(group(k)).Kind <> firstKind Then allSame = False
        If gSyms(group(k)).Vis <> visAll Then allSame = False
        If gSyms(group(k)).MultiName Then allSame = False
        If gSyms(group(k)).DeclNorm <> gSyms(group(0)).DeclNorm Then allSame = False
        If gSyms(group(k)).Vis = 1 Then pubCount = pubCount + 1
    Next k

    If Not allSame Then
        ' differentiate "different kind" from "same kind, different text"
        For k = 1 To gc - 1
            If gSyms(group(k)).Kind <> firstKind Then
                AddConflict "name '" & gSyms(group(0)).Name & "' has different declaration kinds"
                Exit Sub
            End If
        Next k
    End If

    If firstKind = 5 Or firstKind = 6 Then
        AddConflict "Type/Enum collision: " & gSyms(group(0)).Name
        Exit Sub
    End If

    If (firstKind = 3 Or firstKind = 4) And allSame Then
        For k = 1 To gc - 1
            MarkDrop gSyms(group(k))
            LogLine "deduped " & gSyms(group(k)).Name & " from " & gModName(gSyms(group(k)).ModIdx)
        Next k
        Exit Sub
    End If

    If gSyms(group(0)).Key = "MAIN" And gStartupMain Then
        AddConflict "Sub Main is defined more than once; entry point is ambiguous"
        Exit Sub
    End If

    If pubCount >= 2 Then
        AddConflict "duplicate Public symbol: " & gSyms(group(0)).Name
        Exit Sub
    End If

    If strict Then
        AddConflict "private collision: " & gSyms(group(0)).Name & " (strict mode)"
        Exit Sub
    End If

    If pubCount = 1 Then
        For k = 0 To gc - 1
            If gSyms(group(k)).Vis = 0 Then RenameSym group(k)
        Next k
    Else
        For k = 1 To gc - 1
            RenameSym group(k)
        Next k
    End If
End Sub

Private Sub MarkDrop(ByRef sym As MinSym)
    Dim i As Long

    For i = sym.LineNo To sym.ContEnd
        If i >= 1 And i <= gModLineCount(sym.ModIdx) Then
            gModDrop(sym.ModIdx, i) = True
        End If
    Next i
End Sub

Private Sub RenameSym(ByVal si As Long)
    Dim oldName As String
    Dim newName As String

    oldName = gSyms(si).Name
    If gSyms(si).Kind = 4 Then
        AddAliasIfMissing gSyms(si).ModIdx, gSyms(si).LineNo, gSyms(si).ContEnd, oldName
    End If
    newName = MakeUniqueName(oldName, gModName(gSyms(si).ModIdx))
    If gRenCount > UBound(gRens) Then ReDim Preserve gRens(0 To gRenCount + 63)
    gRens(gRenCount).ModIdx = gSyms(si).ModIdx
    gRens(gRenCount).OldKey = gSyms(si).Key
    gRens(gRenCount).NewName = newName
    gRenCount = gRenCount + 1
    LogLine "renamed " & oldName & " -> " & newName & " in " & gModName(gSyms(si).ModIdx)
End Sub

' A renamed Declare keeps its Win32 entry point. Without an explicit Alias,
' VB6 would look up the new VB name in the DLL, which does not exist.
Private Sub AddAliasIfMissing(ByVal m As Long, ByVal lineNo As Long, ByVal contEnd As Long, _
                              ByVal oldName As String)
    Dim i As Long
    Dim s As String
    Dim u As String
    Dim p As Long
    Dim q As Long

    For i = lineNo To contEnd
        s = gModLines(m, i)
        u = UCase$(s)
        If InStr(u, "ALIAS") > 0 Then Exit Sub
        If InStr(u, "LIB") > 0 Then
            p = InStr(u, "LIB")
            p = InStr(p, s, """")
            If p = 0 Then Exit Sub
            q = InStr(p + 1, s, """")
            If q = 0 Then Exit Sub
            gModLines(m, i) = Left$(s, q) & " Alias """ & oldName & """" & Mid$(s, q + 1)
            Exit Sub
        End If
    Next i
End Sub

Private Function MakeUniqueName(ByVal base As String, ByVal modName As String) As String
    Dim suffix As String
    Dim cand As String
    Dim n As Long

    suffix = SanitizeIdent(modName)
    cand = base & "_" & suffix
    If Len(cand) > 200 Then cand = Left$(cand, 200)
    n = 1
    Do While NameUsed(cand)
        n = n + 1
        cand = base & "_" & suffix & "_" & CStr(n)
        If Len(cand) > 200 Then cand = Left$(cand, 200)
    Loop
    AddUsed cand
    MakeUniqueName = cand
End Function

Public Function SanitizeIdent(ByVal s As String) As String
    Dim i As Long
    Dim ch As String
    Dim out As String

    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If IsIdentChar(ch) Then
            out = out & ch
        Else
            out = out & "_"
        End If
    Next i
    If Len(out) = 0 Then out = "m"
    If Not IsIdentStart(Left$(out, 1)) Then out = "_" & out
    SanitizeIdent = out
End Function

Private Sub BuildOutput(ByVal combinedName As String)
    Dim m As Long, i As Long, last As Long
    Dim raw As String
    Dim u As String

    gOutCount = 0
    ReDim gOutLines(0 To 255)

    AddOut "Attribute VB_Name = """ & combinedName & """"
    AddOut "'==============================================================================="
    AddOut "' GENERATED by tools\MinProjectVB6 - do not edit by hand."
    AddOut "' Merged from " & CStr(gModCount) & " standard modules."
    AddOut "'==============================================================================="
    AddOut "Option Explicit"
    If gEmitBase Then AddOut "Option Base " & CStr(gBaseVal)
    If gEmitCompare Then
        If gCompareVal = 1 Then AddOut "Option Compare Text" Else AddOut "Option Compare Binary"
    End If
    If gEmitPrivate Then AddOut "Option Private Module"
    AddOut ""

    For i = 0 To gConstCount - 1
        If Not gConstDrop(i) Then
            AddOut gModLines(gConsts(i).ModIdx, gConsts(i).LineNo)
        End If
    Next i
    If gConstCount > 0 Then AddOut ""

    For m = 0 To gModCount - 1
        AddOut "'--- " & gModName(m) & " (declarations) ---"
        last = gModLineCount(m)
        If gModFirstProc(m) > 0 Then last = gModFirstProc(m) - 1
        For i = 1 To last
            If Not gModDrop(m, i) Then
                raw = gModLines(m, i)
                u = UCase$(Trim$(raw))
                If Left$(u, 9) <> "ATTRIBUTE" Then
                    If Left$(u, 6) <> "OPTION" Then
                        If Left$(u, 6) <> "#CONST" Then
                            AddOut ApplyRenames(m, raw)
                        End If
                    End If
                End If
            End If
        Next i
    Next m

    For m = 0 To gModCount - 1
        If gModFirstProc(m) > 0 Then
            AddOut "'--- " & gModName(m) & " (procedures) ---"
            For i = gModFirstProc(m) To gModLineCount(m)
                If Not gModDrop(m, i) Then
                    AddOut ApplyRenames(m, gModLines(m, i))
                End If
            Next i
        End If
    Next m
End Sub

Private Sub AddOut(ByVal s As String)
    If gOutCount > UBound(gOutLines) Then ReDim Preserve gOutLines(0 To gOutCount + 255)
    gOutLines(gOutCount) = s
    gOutCount = gOutCount + 1
End Sub

Private Function ApplyRenames(ByVal m As Long, ByVal srcLine As String) As String
    Dim i As Long
    Dim ch As String
    Dim out As String
    Dim inQuote As Boolean
    Dim tok As String
    Dim prev As String
    Dim nextTwo As String
    Dim startPos As Long

    If gRenCount = 0 Then
        ApplyRenames = srcLine
        Exit Function
    End If
    If Left$(LTrim$(srcLine), 1) = "#" Then
        ApplyRenames = srcLine
        Exit Function
    End If

    i = 1
    Do While i <= Len(srcLine)
        ch = Mid$(srcLine, i, 1)
        If inQuote Then
            out = out & ch
            If ch = """" Then
                If i < Len(srcLine) Then
                    If Mid$(srcLine, i + 1, 1) = """" Then
                        out = out & """"
                        i = i + 1
                    Else
                        inQuote = False
                    End If
                Else
                    inQuote = False
                End If
            End If
            i = i + 1
        ElseIf ch = """" Then
            inQuote = True
            out = out & ch
            i = i + 1
        ElseIf ch = "'" Then
            out = out & Mid$(srcLine, i)
            Exit Do
        ElseIf IsIdentStart(ch) Then
            startPos = i
            tok = ""
            Do While i <= Len(srcLine)
                ch = Mid$(srcLine, i, 1)
                If IsIdentChar(ch) Then
                    tok = tok & ch
                    i = i + 1
                Else
                    Exit Do
                End If
            Loop
            prev = PrevChar(out)
            nextTwo = Mid$(srcLine, i, 2)
            If prev = "." Then
                out = out & tok
            ElseIf nextTwo = ":=" Then
                out = out & tok
            Else
                out = out & RenameToken(m, tok)
            End If
        Else
            out = out & ch
            i = i + 1
        End If
    Loop
    ApplyRenames = out
End Function

Private Function PrevChar(ByVal s As String) As String
    Dim i As Long
    Dim ch As String

    For i = Len(s) To 1 Step -1
        ch = Mid$(s, i, 1)
        If ch <> " " And ch <> vbTab Then
            PrevChar = ch
            Exit Function
        End If
    Next i
End Function

Private Function RenameToken(ByVal m As Long, ByVal tok As String) As String
    Dim i As Long
    Dim u As String

    u = UCase$(tok)
    For i = 0 To gRenCount - 1
        If gRens(i).ModIdx = m Then
            If gRens(i).OldKey = u Then
                RenameToken = gRens(i).NewName
                Exit Function
            End If
        End If
    Next i
    RenameToken = tok
End Function

Private Function WriteVbp(ByRef vbpLines() As String, ByVal combinedName As String, _
                          ByVal combinedBase As String, ByVal outBas As String, _
                          ByVal outVbp As String, ByRef errMsg As String) As Boolean
    Dim out() As String
    Dim c As Long
    Dim i As Long
    Dim inserted As Boolean
    Dim srcLine As String
    Dim exeName As String

    ReDim out(0 To UBound(vbpLines) + 1)
    inserted = False
    c = 0
    For i = 0 To UBound(vbpLines)
        srcLine = vbpLines(i)
        If IsBasModuleLine(srcLine) Then
            If Not inserted Then
                out(c) = "Module=" & combinedName & "; " & BaseName(outBas)
                c = c + 1
                inserted = True
            End If
        ElseIf StartsWithI(srcLine, "Name=") Then
            out(c) = "Name=""" & combinedBase & """"
            c = c + 1
        ElseIf StartsWithI(srcLine, "ExeName32=") Then
            exeName = Unquote(AfterEq(srcLine))
            If Len(ExtOf(exeName)) = 0 Then
                out(c) = "ExeName32=""" & combinedBase & ".exe"""
            Else
                out(c) = "ExeName32=""" & combinedBase & ExtOf(exeName) & """"
            End If
            c = c + 1
        Else
            out(c) = srcLine
            c = c + 1
        End If
    Next i
    If Not inserted Then
        out(c) = "Module=" & combinedName & "; " & BaseName(outBas)
        c = c + 1
    End If
    If c > 0 Then ReDim Preserve out(0 To c - 1)
    WriteVbp = WriteTextFile(outVbp, Join(out, vbCrLf) & vbCrLf, errMsg)
End Function

Private Function IsBasModuleLine(ByVal srcLine As String) As Boolean
    Dim nm As String, rel As String

    If ParseModuleLine(srcLine, nm, rel) Then
        IsBasModuleLine = HasExt(rel, ".bas")
    End If
End Function

Private Function ParseModuleLine(ByVal srcLine As String, ByRef nm As String, ByRef rel As String) As Boolean
    Dim s As String
    Dim p As Long

    s = Trim$(srcLine)
    If InStr(UCase$(s), "MODULE=") <> 1 Then Exit Function
    s = Mid$(s, 8)
    p = InStr(s, ";")
    If p = 0 Then Exit Function
    nm = Trim$(Left$(s, p - 1))
    rel = Trim$(Mid$(s, p + 1))
    ParseModuleLine = True
End Function

Private Function HasExt(ByVal path As String, ByVal ext As String) As Boolean
    Dim u As String, e As String

    u = UCase$(path)
    e = UCase$(ext)
    If Len(u) < Len(e) Then Exit Function
    HasExt = (Right$(u, Len(e)) = e)
End Function

Private Function StartsWithI(ByVal s As String, ByVal p As String) As Boolean
    StartsWithI = (UCase$(Left$(s, Len(p))) = UCase$(p))
End Function

Private Function AfterEq(ByVal srcLine As String) As String
    Dim p As Long

    p = InStr(srcLine, "=")
    If p = 0 Then Exit Function
    AfterEq = Trim$(Mid$(srcLine, p + 1))
End Function

Private Function Unquote(ByVal s As String) As String
    s = Trim$(s)
    If Len(s) >= 2 Then
        If Left$(s, 1) = """" And Right$(s, 1) = """" Then
            s = Mid$(s, 2, Len(s) - 2)
        End If
    End If
    Unquote = s
End Function
