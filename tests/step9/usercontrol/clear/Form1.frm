VERSION 5.00
Begin VB.Form Form1
   BackColor       =   &H00C0FFFF&
   Caption         =   "Clear"
   ClientHeight    =   4500
   ClientLeft      =   1500
   ClientTop       =   1500
   ClientWidth     =   7500
   LinkTopic       =   "Form1"
   ScaleHeight     =   300
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   500
   StartUpPosition =   0  'Manual
   Begin Clear.Round Round1
      Height          =   1500
      Left            =   300
      TabIndex        =   0
      Top             =   300
      Width           =   1500
   End
   Begin Clear.Ink Ink1
      Height          =   1500
      Left            =   1350
      TabIndex        =   1
      Top             =   300
      Width           =   1500
   End
   Begin Clear.Asks Asks1
      Height          =   1500
      Left            =   3300
      TabIndex        =   2
      Top             =   300
      Width           =   1500
   End
   Begin Clear.Ink Ink2
      Height          =   1500
      Left            =   3300
      TabIndex        =   3
      Top             =   300
      Width           =   1500
   End
   Begin Clear.Holder Holder1
      Height          =   1500
      Left            =   5250
      TabIndex        =   4
      Top             =   300
      Width           =   1500
   End
   Begin VB.PictureBox Picture1
      Height          =   1500
      Left            =   1950
      TabIndex        =   5
      Top             =   900
      Width           =   1500
      BackColor       =   &H00C0C0C0&
   End
   Begin VB.Label Label1
      Height          =   240
      Left            =   450
      TabIndex        =   6
      Top             =   600
      Width           =   3000
      BackStyle       =   0  'Transparent
      Caption         =   "behind behind behind behind behind"
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Paint()
    Dim i As Long
    For i = -300 To 500 Step 12
        Line (i, 0)-(i + 300, 300), &HA0A0A0
    Next
End Sub

Private Sub Form_Click()
    Say "form"
End Sub

Private Sub Label1_Click()
    Say "label"
End Sub

Private Sub Picture1_Click()
    Say "picture"
End Sub

Private Sub Picture1_Paint()
    Picture1.Line (0, 0)-(5000, 5000), vbRed
End Sub

Private Sub Round1_Click()
    Say "round"
End Sub

Private Sub Ink1_Click()
    Say "ink 1"
End Sub

Private Sub Ink2_Click()
    Say "ink 2"
End Sub

Private Sub Asks1_Click()
    Say "asks"
End Sub

Private Sub Holder1_Click()
    Say "holder"
End Sub
