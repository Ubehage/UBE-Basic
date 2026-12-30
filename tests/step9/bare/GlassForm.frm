VERSION 5.00
Object = "{00000000-0000-0000-0000-000000000000}#1.0#0"; "UbeBare.ocx"
Begin VB.Form GlassForm
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   0  'None
   Caption         =   "Glass"
   ClientHeight    =   3750
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6000
   ScaleHeight     =   250
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   400
   StartUpPosition =   0  'Manual
   Begin UbeBare.Glass Glass1
      Height          =   1500
      Left            =   300
      TabIndex        =   0
      Top             =   300
      Width           =   3000
   End
   Begin VB.PictureBox Picture1
      BackColor       =   &H00C0C0C0&
      Height          =   900
      Left            =   900
      TabIndex        =   1
      Top             =   1200
      Width           =   1500
   End
   Begin VB.TextBox Text1
      Height          =   300
      Left            =   3900
      TabIndex        =   2
      Text            =   "form"
      Top             =   300
      Width           =   1500
   End
End
Attribute VB_Name = "GlassForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mSaid As String

Private Sub Form_Paint()
    Dim i As Long
    For i = -250 To 400 Step 12
        Line (i, 0)-(i + 250, 250), &HA0A0A0
    Next
End Sub

Private Sub Form_Click()
    mSaid = mSaid & "form;"
End Sub

Private Sub Picture1_Click()
    mSaid = mSaid & "picture;"
End Sub

Private Sub Picture1_Paint()
    Picture1.Line (0, 0)-(5000, 5000), vbRed
End Sub

Private Sub Glass1_Click(ByVal On1 As String)
    mSaid = mSaid & On1 & ";"
End Sub

Private Sub Hit(ByVal X As Long, ByVal Y As Long, ByVal Wanted As String)
    mSaid = ""
    ClickAt 1, X, Y
    Settle 0.25
    Check "click at " & X & "," & Y, mSaid, Wanted & ";"
End Sub

Public Sub Steps()
    Dim n As Long
    Move 0, 0
    Settle 1
    Check "hWnd in Paint", Glass1.Handle, "same"
    Hit 50, 60, "glass"                     ' the left half of the disc
    Hit 90, 60, "form"                      ' the right half: HitTest does not say so
    Hit 130, 30, "label"
    Hit 200, 35, "form"
    Hit 130, 110, "picture"
    n = Glass1.Paints
    Settle 0.5
    Check "it does not paint for nothing", Glass1.Paints - n, "0"
    Settle 1
    Check "a constituent with a window", Glass1.AddBox(), "added"
    Settle 0.5
    Hit 150, 90, "box"
    SendKeys "xy", True
    Settle 0.3
    Check "typing there", InStr(Glass1.BoxText, "xy") > 0, "True"
    Glass1.Mark
    Settle 1.5                              ' (a red bar)
    Glass1.LabelText = "other words"
    Glass1.Color = vbGreen
    Glass1.MoveBox 100, 38
    Settle 0.5
    Hit 150, 68, "box"
    Hit 200, 95, "form"
    Settle 1.5
    Glass1.Move 60, 100
    Settle 0.5
    Hit 90, 150, "glass"
    Hit 200, 110, "form"
    Settle 1.5
    Glass1.Visible = False
    Settle 1
    Glass1.Visible = True
    BackColor = &HFFFFC0
    Settle 1.5
    Say Good & " good, " & Wrong & " wrong"
    Text1.Text = Good & " good, " & Wrong & " wrong"
    Settle 2.5
    Unload Me
End Sub
