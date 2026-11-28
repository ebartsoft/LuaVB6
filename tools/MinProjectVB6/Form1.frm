VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "VB6 Min Project"
   ClientHeight    =   6660
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   9000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6660
   ScaleWidth      =   9000
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtLog 
      Height          =   3900
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   7
      Top             =   2460
      Width           =   8760
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "Close"
      Height          =   375
      Left            =   7680
      TabIndex        =   6
      Top             =   1920
      Width           =   1200
   End
   Begin VB.CommandButton cmdRun 
      Caption         =   "Make min version"
      Height          =   375
      Left            =   120
      TabIndex        =   5
      Top             =   1920
      Width           =   2400
   End
   Begin VB.CheckBox chkForce 
      Caption         =   "Overwrite existing output (keep .bak)"
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   1500
      Width           =   6000
   End
   Begin VB.CheckBox chkStrict 
      Caption         =   "Strict: cancel instead of renaming private conflicts"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   1140
      Width           =   6000
   End
   Begin VB.CommandButton cmdBrowse 
      Caption         =   "Browse..."
      Height          =   315
      Left            =   7560
      TabIndex        =   2
      Top             =   420
      Width           =   1320
   End
   Begin VB.TextBox txtVbp 
      Height          =   315
      Left            =   120
      TabIndex        =   1
      Top             =   420
      Width           =   7320
   End
   Begin VB.Label lblVbp 
      Caption         =   "Project (.vbp):"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   3000
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdBrowse_Click()
    Dim s As String

    s = BrowseForVbp(Me.hWnd, txtVbp.Text)
    If Len(s) > 0 Then txtVbp.Text = s
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdRun_Click()
    Dim vbp As String
    Dim outVbp As String
    Dim code As Long
    Dim errMsg As String

    vbp = Trim$(txtVbp.Text)
    If Len(vbp) = 0 Then
        MsgBox "Select a .vbp first.", vbExclamation, "VB6 Min Project"
        Exit Sub
    End If
    outVbp = DefaultOutVbp(vbp)

    Screen.MousePointer = vbHourglass
    code = RunMinify(vbp, outVbp, (chkStrict.Value = 1), (chkForce.Value = 1), errMsg)
    Screen.MousePointer = vbDefault

    txtLog.Text = GetLogText()
    If Len(errMsg) > 0 Then
        MsgBox errMsg, vbExclamation, "VB6 Min Project"
    ElseIf code = 2 Then
        MsgBox "Conflicts found. No output was written. See the log.", vbExclamation, "VB6 Min Project"
    ElseIf code = 0 Then
        MsgBox "Wrote:" & vbCrLf & outVbp & vbCrLf & BasPathFor(outVbp), _
               vbInformation, "VB6 Min Project"
    End If
End Sub

Private Sub Form_Load()
    txtLog.Text = "Select a .vbp, then click Make min version." & vbCrLf & vbCrLf & _
                  "The output is written next to the project as <name>_min.vbp and" & vbCrLf & _
                  "<name>_min.bas. Original files are never modified."
End Sub
