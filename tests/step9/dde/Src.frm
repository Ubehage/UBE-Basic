VERSION 5.00
Begin VB.Form frmS 
   Caption         =   "Source"
   ClientHeight    =   2400
   ClientLeft      =   600
   ClientTop       =   900
   ClientWidth     =   4800
   LinkMode        =   1  'Source
   LinkTopic       =   "TheTopic"
   ScaleHeight     =   2400
   ScaleWidth      =   4800
   Begin VB.Timer tmr 
      Enabled         =   0   'False
      Interval        =   300
      Left            =   3600
      Top             =   1200
   End
   Begin VB.PictureBox Pic 
      AutoRedraw      =   -1  'True
      Height          =   600
      Left            =   2400
      ScaleHeight     =   540
      ScaleWidth      =   1140
      TabIndex        =   4
      Top             =   1200
      Width           =   1200
   End
   Begin VB.TextBox Arr 
      Height          =   300
      Index           =   1
      Left            =   120
      TabIndex        =   3
      Text            =   "arr one"
      Top             =   1200
      Width           =   2000
   End
   Begin VB.CommandButton Btn 
      Caption         =   "button"
      Height          =   300
      Left            =   120
      TabIndex        =   2
      Top             =   1600
      Width           =   2000
   End
   Begin VB.TextBox Text1 
      Height          =   300
      Left            =   120
      TabIndex        =   0
      Text            =   "first text"
      Top             =   120
      Width           =   2000
   End
   Begin VB.Label Lab 
      Caption         =   "label text"
      Height          =   300
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Width           =   2000
   End
End
Attribute VB_Name = "frmS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mCancel As Integer
Private mLater As String

Private Sub Form_Load()
    Pic.Line (0, 0)-(400, 400), vbRed, BF
    Say "S load, mode " & LinkMode & " topic " & LinkTopic
End Sub

Private Sub Form_LinkOpen(Cancel As Integer)
    Say "S LinkOpen cancel " & Cancel & " -> " & mCancel
    If mCancel Then Cancel = True: mCancel = 0
End Sub

Private Sub Form_LinkClose()
    Say "S LinkClose"
End Sub

Private Sub Form_LinkError(LinkErr As Integer)
    Say "S LinkError " & LinkErr
End Sub

Private Sub Form_LinkExecute(CmdStr As String, Cancel As Integer)
    Dim p As Long, w As String, r As String
    Say "S LinkExecute [" & CmdStr & "] cancel " & Cancel
    p = InStr(CmdStr & " ", " "): w = Left$(CmdStr, p - 1): r = Mid$(CmdStr, p + 1)
    Select Case w
    Case "set": Text1.Text = r: Cancel = 0
    Case "lab": Lab.Caption = r: Cancel = 0
    Case "pic": Pic.Line (0, 0)-(400, 400), vbBlue, BF: Cancel = 0
    Case "picsend": Pic.LinkSend: Cancel = 0
    Case "refuse": mCancel = True: Cancel = 0
    Case "fail": Err.Raise 1234
    Case "slow": Dim t As Single: t = Timer: Do While Timer < t + 2: Loop: Cancel = 0
    Case "later", "topic", "mode", "quit": mLater = CmdStr: tmr.Enabled = True: Cancel = 0
    End Select
End Sub

Private Sub Text1_Change()
    Say "S Text1_Change " & Text1.Text
End Sub

Private Sub tmr_Timer()
    Dim p As Long, w As String, r As String
    tmr.Enabled = False
    p = InStr(mLater & " ", " "): w = Left$(mLater, p - 1): r = Mid$(mLater, p + 1)
    On Error Resume Next
    Select Case w
    Case "later": Text1.Text = r
    Case "topic": LinkTopic = r: Say "S topic " & Err.Number & " " & LinkTopic & " mode " & LinkMode
    Case "mode": LinkMode = CInt(r): Say "S mode " & Err.Number & " " & LinkMode
    Case "quit": Unload Me
    End Select
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Say "S unload"
End Sub
