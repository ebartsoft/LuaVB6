Attribute VB_Name = "MinMain"
Option Explicit

'===============================================================================
' Startup object. With arguments the tool runs headless; with none it shows
' the form.
'===============================================================================

Public Sub Main()
    On Error GoTo Oops

    If Len(Trim$(Command$)) = 0 Then
        Form1.Show vbModal
    Else
        RunCli Command$
        End
    End If
    Exit Sub
Oops:
    ' Never leave a headless run blocked on a VB6 error dialog.
    Dim f As Integer
    On Error Resume Next
    f = FreeFile
    Open App.Path & "\error.txt" For Output As #f
    Print #f, "ERR " & CStr(Err.Number) & ": " & Err.Description
    Close #f
    End
End Sub
