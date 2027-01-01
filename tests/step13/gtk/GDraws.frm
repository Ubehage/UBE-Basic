VERSION 5.00
Begin VB.GtkForm GDraws
   Caption         =   "Pictures of GTK"
   ClientHeight    =   4500
   ClientLeft      =   1500
   ClientTop       =   1500
   ClientWidth     =   7500
   DrawWidth       =   2
   Begin VB.GtkPictureBox Bar1
      Align           =   1  'Align Top
      Height          =   480
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7500
      Begin VB.GtkCommandButton Command1
         Caption         =   "On a picture"
         Height          =   360
         Left            =   60
         TabIndex        =   1
         Top             =   45
         Width           =   1455
      End
   End
   Begin VB.GtkPictureBox Picture1
      AutoRedraw      =   -1  'True
      Height          =   1500
      Left            =   240
      ScaleMode       =   3  'Pixel
      TabIndex        =   2
      Top             =   720
      Width           =   2400
   End
   Begin VB.GtkPictureBox Picture2
      BackColor       =   &H00C0FFFF&
      Height          =   1500
      Left            =   2880
      TabIndex        =   3
      Top             =   720
      Width           =   2400
   End
   Begin VB.GtkPictureBox Picture3
      AutoSize        =   -1  'True
      Height          =   900
      Left            =   5520
      TabIndex        =   4
      Top             =   720
      Width           =   900
   End
   Begin VB.GtkImage Image1
      Height          =   300
      Left            =   240
      Top             =   2520
      Width           =   300
   End
   Begin VB.GtkImage Image2
      BorderStyle     =   1  'Fixed Single
      Height          =   1440
      Left            =   1200
      Stretch         =   -1  'True
      Top             =   2520
      Width           =   1440
   End
   Begin VB.GtkImage Image3
      Height          =   300
      Left            =   2880
      Top             =   2520
      Width           =   300
   End
End
Attribute VB_Name = "GDraws"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public IsActive As Boolean
Public Paints As Long
Public BoxPaints As Long

Private Sub GtkForm_Activate()
    IsActive = True
End Sub

Private Sub GtkForm_Paint()
    Paints = Paints + 1
    Line (0, ScaleHeight)-(ScaleWidth, 480), vbRed
    CurrentX = 3000: CurrentY = 3900
    ForeColor = vbBlue
    Print "Printed on the form"
End Sub

Private Sub GtkForm_Resize()
    Tell "Resize " & ScaleWidth & " " & ScaleHeight & " bar " & Bar1.Width
End Sub

Private Sub Picture2_Paint()
    BoxPaints = BoxPaints + 1
    Picture2.Circle (Picture2.ScaleWidth / 2, Picture2.ScaleHeight / 2), 500, vbRed
    Picture2.Line (100, 100)-(700, 400), vbGreen, BF
End Sub

Private Sub Picture2_Resize()
    Tell "Picture2 Resize " & Picture2.ScaleWidth & " " & Picture2.ScaleHeight
End Sub

Private Sub Picture3_Change()
    Tell "Picture3 Change " & Picture3.Width & " " & Picture3.Height
End Sub

Private Sub Picture1_Click()
    Tell "Picture1 Click"
End Sub

Private Sub Picture1_GotFocus()
    Tell "Picture1 GotFocus"
End Sub

Private Sub Picture1_KeyPress(KeyAscii As Integer)
    Tell "Picture1 KeyPress " & KeyAscii
End Sub

Private Sub Picture1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Tell "Picture1 MouseDown " & Button & " " & (Abs(X - 40) <= 2) & " " & (Abs(Y - 30) <= 2)
End Sub

Private Sub Image2_Click()
    Tell "Image2 Click"
End Sub

Private Sub Command1_Click()
    Tell "Command1 Click"
End Sub
