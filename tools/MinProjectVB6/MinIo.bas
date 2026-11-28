Attribute VB_Name = "MinIo"
Option Explicit

'===============================================================================
' File and path helpers for the min-project generator.
' Sources are ANSI VB6 text; every read is widened with the system code page
' and every write is narrowed again, so non-ASCII bytes survive unchanged.
'===============================================================================

Public Function ReadTextFile(ByVal path As String, ByRef errMsg As String) As String
    Dim f As Integer
    Dim n As Long
    Dim b() As Byte

    On Error GoTo Oops
    f = FreeFile
    Open path For Binary Access Read As #f
    n = LOF(f)
    If n > 0 Then
        ReDim b(0 To n - 1)
        Get #f, , b
    End If
    Close #f
    If n = 0 Then
        ReadTextFile = ""
    Else
        ReadTextFile = StrConv(b, vbUnicode)
    End If
    Exit Function
Oops:
    errMsg = "cannot read " & path & ": " & Err.Description
    On Error Resume Next
    Close #f
End Function

Public Function WriteTextFile(ByVal path As String, ByVal text As String, _
                              ByRef errMsg As String) As Boolean
    Dim f As Integer
    Dim b() As Byte

    On Error GoTo Oops
    f = FreeFile
    Open path For Binary Access Write As #f
    If Len(text) > 0 Then
        b = StrConv(text, vbFromUnicode)
        Put #f, , b
    End If
    Close #f
    WriteTextFile = True
    Exit Function
Oops:
    errMsg = "cannot write " & path & ": " & Err.Description
    On Error Resume Next
    Close #f
End Function

Public Function SplitLines(ByVal text As String) As String()
    Dim t As String
    Dim a() As String
    Dim n As Long

    t = Replace(text, vbCrLf, vbLf)
    t = Replace(t, vbCr, vbLf)
    a = Split(t, vbLf)
    n = UBound(a)
    If n >= 0 Then
        If Len(a(n)) = 0 Then
            If n = 0 Then
                ReDim a(0 To 0)
                a(0) = ""
            Else
                ReDim Preserve a(0 To n - 1)
            End If
        End If
    End If
    SplitLines = a
End Function

Public Function FileExists(ByVal path As String) As Boolean
    If Len(path) = 0 Then Exit Function
    On Error Resume Next
    FileExists = (Len(Dir$(path, vbNormal)) > 0)
    On Error GoTo 0
End Function

Public Function DirName(ByVal path As String) As String
    Dim i As Long

    i = InStrRev(path, "\")
    If i > 0 Then
        DirName = Left$(path, i - 1)
    Else
        DirName = "."
    End If
End Function

Public Function BaseName(ByVal path As String) As String
    Dim i As Long

    i = InStrRev(path, "\")
    BaseName = Mid$(path, i + 1)
End Function

Public Function StripExt(ByVal name As String) As String
    Dim i As Long

    i = InStrRev(name, ".")
    If i > 1 Then
        StripExt = Left$(name, i - 1)
    Else
        StripExt = name
    End If
End Function

Public Function ExtOf(ByVal name As String) As String
    Dim i As Long

    i = InStrRev(name, ".")
    If i > 1 Then ExtOf = Mid$(name, i)
End Function

Public Function CombinePath(ByVal dir As String, ByVal rel As String) As String
    If Len(rel) = 0 Then Exit Function
    If Left$(rel, 1) = "\" Then
        CombinePath = rel
    ElseIf Len(rel) >= 2 Then
        If Mid$(rel, 2, 1) = ":" Then
            CombinePath = rel
        Else
            If Right$(dir, 1) = "\" Then
                CombinePath = dir & rel
            Else
                CombinePath = dir & "\" & rel
            End If
        End If
    Else
        If Right$(dir, 1) = "\" Then
            CombinePath = dir & rel
        Else
            CombinePath = dir & "\" & rel
        End If
    End If
End Function

Public Function FullPathOf(ByVal path As String) As String
    If Len(path) = 0 Then Exit Function
    If Left$(path, 1) = "\" Then
        FullPathOf = path
    ElseIf Len(path) >= 2 Then
        If Mid$(path, 2, 1) = ":" Then
            FullPathOf = path
        Else
            FullPathOf = CurDir$ & "\" & path
        End If
    Else
        FullPathOf = CurDir$ & "\" & path
    End If
End Function

Public Function SameFolder(ByVal a As String, ByVal b As String) As Boolean
    Dim x As String, y As String

    x = UCase$(FullPathOf(a))
    y = UCase$(FullPathOf(b))
    Do While Len(x) > 1 And Right$(x, 1) = "\"
        x = Left$(x, Len(x) - 1)
    Loop
    Do While Len(y) > 1 And Right$(y, 1) = "\"
        y = Left$(y, Len(y) - 1)
    Loop
    SameFolder = (x = y)
End Function

Public Function BackupFile(ByVal path As String, ByRef errMsg As String) As Boolean
    On Error GoTo Oops
    If FileExists(path & ".bak") Then Kill path & ".bak"
    FileCopy path, path & ".bak"
    BackupFile = True
    Exit Function
Oops:
    errMsg = "cannot back up " & path & ": " & Err.Description
End Function
