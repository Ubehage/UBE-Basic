VERSION 5.00
Object = "{00000000-0000-0000-0000-000000000000}#1.0#0"; "UbeBare.ocx"
Begin VB.Form BareForm
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   0  'None
   Caption         =   "Bare"
   ClientHeight    =   5250
   ClientLeft      =   1500
   ClientTop       =   1500
   ClientWidth     =   7500
   ScaleHeight     =   350
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   500
   StartUpPosition =   0  'Manual
   Begin UbeBare.Disc Disc1
      Height          =   1500
      Left            =   300
      TabIndex        =   0
      Top             =   300
      Width           =   1500
   End
   Begin UbeBare.Ring Ring1
      Height          =   1500
      Left            =   1350
      TabIndex        =   1
      Top             =   300
      Width           =   1500
   End
   Begin UbeBare.Halves Halves1
      Height          =   1500
      Left            =   3300
      TabIndex        =   2
      Top             =   300
      Width           =   1500
   End
   Begin UbeBare.Ring Ring2
      Height          =   1500
      Left            =   3300
      TabIndex        =   3
      Top             =   300
      Width           =   1500
   End
   Begin UbeBare.Nest Nest1
      Height          =   1500
      Left            =   300
      TabIndex        =   4
      Top             =   3000
      Width           =   3000
   End
   Begin UbeBare.Pad Pad1
      Height          =   900
      Left            =   3600
      TabIndex        =   5
      Top             =   3000
      Width           =   2700
      Text            =   "abc"
   End
   Begin UbeBare.Pad Pad2
      Height          =   900
      Left            =   3600
      TabIndex        =   6
      Top             =   4050
      Width           =   2700
      ToolTipText     =   "the tip of Pad2"
   End
   Begin VB.TextBox Text1
      Height          =   300
      Left            =   5250
      TabIndex        =   7
      Text            =   "form"
      Top             =   300
      Width           =   1500
   End
   Begin VB.PictureBox Picture1
      BackColor       =   &H00C0C0C0&
      Height          =   1500
      Left            =   1950
      TabIndex        =   8
      Top             =   900
      Width           =   1500
   End
   Begin VB.Label Label1
      BackStyle       =   0  'Transparent
      Caption         =   "behind behind behind behind behind"
      Height          =   240
      Left            =   450
      TabIndex        =   9
      Top             =   600
      Width           =   3000
   End
End
Attribute VB_Name = "BareForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mSaid As String
Private mDrag As String

Private Sub Form_Paint()
    Dim i As Long
    For i = -350 To 500 Step 12
        Line (i, 0)-(i + 350, 350), &HA0A0A0
    Next
End Sub

Private Sub Hear(ByVal What As String)
    mSaid = mSaid & What & ";"
End Sub

Private Sub Form_Click()
    Hear "form"
End Sub

Private Sub Label1_Click()
    Hear "label"
End Sub

Private Sub Picture1_Click()
    Hear "picture"
End Sub

Private Sub Picture1_Paint()
    Picture1.Line (0, 0)-(5000, 5000), vbRed
End Sub

Private Sub Disc1_Click()
    Hear "disc"
End Sub

Private Sub Ring1_Click()
    Hear "ring 1"
End Sub

Private Sub Ring1_Dragged(ByVal X As Long, ByVal Y As Long)
    mDrag = X & "," & Y
End Sub

Private Sub Ring2_Click()
    Hear "ring 2"
End Sub

Private Sub Halves1_Click()
    Hear "halves"
End Sub

Private Sub Nest1_Click(ByVal On1 As String)
    Hear "nest " & On1
End Sub

Private Sub Pad1_Click()
    Hear "pad 1"
End Sub

Private Sub Pad1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 120 Then KeyAscii = 121
End Sub

Private Sub Pad1_GotFocus()
    Hear "pad 1 got"
End Sub

Private Sub Pad1_LostFocus()
    Hear "pad 1 lost"
End Sub

Private Sub Pad2_Click()
    Hear "pad 2"
End Sub

Private Function Sx(ByVal X As Long) As Long
    Sx = Left / Screen.TwipsPerPixelX + X
End Function

Private Function Sy(ByVal Y As Long) As Long
    Sy = Top / Screen.TwipsPerPixelY + Y
End Function

Private Sub Hit(ByVal X As Long, ByVal Y As Long, ByVal Wanted As String)
    mSaid = ""
    ClickAt 1, Sx(X), Sy(Y)
    Settle 0.25
    Check "click at " & X & "," & Y, mSaid, Wanted & ";"
End Sub

Private Sub Keys(ByVal Text As String)
    SendKeys Text, True
    Settle 0.3
End Sub

Public Sub Steps()
    Dim s As String
    Move 0, 0
    Settle 1
    Check "at the start", Pad1.Notes, "size180x60 show "
    Check "hWnd is 0", Disc1.Handle & " " & Pad1.Handle, "0 0"
    Check "its place", Pad1.Place, "Pad1 Pad1 180x60"
    Hit 50, 60, "disc"
    Hit 24, 24, "form"
    Hit 70, 90, "form"
    Hit 30, 50, "disc"
    Hit 31, 45, "label"
    Hit 100, 70, "disc"
    Hit 140, 31, "ring 1"
    Hit 140, 80, "picture"
    Hit 225, 150, "picture"
    Hit 226, 25, "halves"
    Hit 270, 30, "ring 2"
    Hit 270, 50, "halves"
    Hit 312, 25, "form"
    Hit 178, 52, "ring 1"
    Hit 215, 48, "label"
    Hit 70, 210, "nest ring"
    Hit 145, 214, "nest label"
    Hit 170, 245, "form"
    Hit 70, 250, "form"
    Settle 1.5
    ' focus and keys
    Text1.SetFocus
    Settle 0.2
    s = Pad1.Notes
    Hit 300, 240, "pad 1 got;pad 1"
    Check "a click gives it the focus", ActiveControl.Name & " " & Pad1.Notes, "Pad1 over enter got "
    Keys "dx{F2}{LEFT}"
    Check "typing", Pad1.Text & " " & Pad1.Notes, "abcdy key113 key37 "
    mSaid = ""
    Keys "{TAB}"
    Check "Tab to the next", ActiveControl.Name & " " & mSaid & Pad1.Notes, "Pad2 pad 1 lost;lost exit "
    Keys "z"
    Check "typing there", Pad2.Text & " " & Pad1.Text, "z abcdy"
    Keys "+{TAB}"
    Check "and back", ActiveControl.Name & " " & Pad1.Notes, "Pad1 enter got "
    Text1.SetFocus
    Settle 0.2
    Check "the form takes it", ActiveControl.Name & " " & Pad1.Notes, "Text1 lost exit "
    Pad2.SetFocus
    Settle 0.2
    Check "SetFocus", ActiveControl.Name, "Pad2"
    Text1.SetFocus
    Settle 0.2
    s = Pad1.Notes
    Keys "%p"
    Check "its letter", ActiveControl.Name & " " & Pad1.Notes, "Pad1 letterp enter got "
    ' the mouse
    MouseTo Sx(480), Sy(20)
    Settle 0.4
    s = Pad1.Notes
    MouseTo Sx(300), Sy(230)
    Settle 0.3
    s = Pad1.Notes
    MouseTo Sx(480), Sy(20)
    Settle 0.4
    Check "over it and away", s & Pad1.Notes, "over away "
    MouseTo Sx(140), Sy(31)
    Settle 0.1
    Press 1, True
    Settle 0.1
    MouseTo Sx(20), Sy(180)
    Settle 0.2
    Press 1, False
    Settle 0.2
    Check "it keeps the mouse", mDrag, "-70,160"
    ' drawing
    Check "drawn outside Paint", Pad1.Mark(), "FF0000 FFFFFF"
    Settle 1.5                       ' (a picture shows the blue square in the corner of the first box)
    Pad1.Text = "new"
    Settle 0.3
    Check "its timer runs", Nest1.Ticks, "True"
    Check "a window on it", Nest1.AddBox(), "724 Can't have windowed child controls on a windowless control."
    MouseTo Sx(300), Sy(300)
    Settle 0.1
    MouseTo Sx(302), Sy(301)
    Settle 2.5                       ' (Pad2's tip is seen)
    MouseTo Sx(145), Sy(214)
    Settle 0.1
    MouseTo Sx(147), Sy(215)
    Settle 2.5                       ' (that of the label on Nest1)
    Disc1.Move 40, 230
    Ring1.Turn
    Ring1.Turn
    Ring2.Move 380, 60
    Label1.Caption = "changed changed changed"
    Nest1.LabelText = "other"
    Settle 1.5
    BackColor = &HFFFFC0
    Picture1.BackColor = vbGreen
    Disc1.Color = vbMagenta
    s = Pad1.Notes
    Pad1.Visible = False
    Settle 0.3
    Check "hidden", Pad1.Notes & Hex$(Point(244, 204)), "hide FFFFC0"
    Pad1.Visible = True
    Settle 0.3
    Check "shown again", Pad1.Notes, "show "
    Pad1.Width = 100
    Settle 0.3
    Check "another size", Pad1.Notes, "size100x60 "
    Settle 1.5
    Say Good & " good, " & Wrong & " wrong"
    Text1.Text = Good & " good, " & Wrong & " wrong"
    Settle 2.5
    Unload Me
End Sub
