VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "Lua 5.4.8 VB6 DLL - Breakout"
   ClientHeight    =   6300
   ClientLeft      =   120
   ClientTop       =   750
   ClientWidth     =   12165
   LinkTopic       =   "Form1"
   ScaleHeight     =   6300
   ScaleWidth      =   12165
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox picGame 
      AutoRedraw      =   -1  'True
      BackColor       =   &H0018180C&
      BorderStyle     =   0  'None
      Height          =   6000
      Left            =   120
      ScaleHeight     =   400
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   400
      TabIndex        =   1
      Top             =   120
      Width           =   6000
   End
   Begin VB.TextBox txtLog 
      Height          =   6000
      Left            =   6240
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   0
      Top             =   120
      Width           =   5760
   End
   Begin VB.Menu mnuGame 
      Caption         =   "Game"
      Begin VB.Menu mnuStart 
         Caption         =   "Start"
      End
      Begin VB.Menu mnuStop 
         Caption         =   "Stop"
      End
      Begin VB.Menu mnuSep 
         Caption         =   "-"
      End
      Begin VB.Menu mnuExit 
         Caption         =   "Exit"
      End
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    picGame.FontName = "Consolas"
    picGame.FontSize = 10
    picGame.ForeColor = &HFFFFFF
    mnuStop.Enabled = False
    txtLog.text = gLog
End Sub

Private Sub Form_Unload(Cancel As Integer)
    gQuit = True
    DoEvents
    End
End Sub

Private Sub mnuStop_Click()
    gQuit = True
End Sub

Private Sub mnuStart_Click()
    gQuit = False
    mnuStart.Enabled = False
    mnuStop.Enabled = True
    RunGame
    On Error Resume Next
    mnuStart.Enabled = True
    mnuStop.Enabled = False
    txtLog.text = gLog
    txtLog.SelStart = Len(txtLog.text)
End Sub

Private Sub mnuExit_Click()
    Unload Me
End Sub

