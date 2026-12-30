VERSION 5.00
Begin VB.Form F
   Caption         =   "m175"
   ClientHeight    =   3000
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4000
   ScaleHeight     =   3000
   ScaleWidth      =   4000
   Begin VB.CheckBox Checked
      Caption         =   "check"
      Height          =   300
      Left            =   100
      TabIndex        =   0
      Top             =   100
      Width           =   1500
   End
   Begin VB.TextBox Color
      Height          =   300
      Left            =   100
      TabIndex        =   1
      Text            =   "text"
      Top             =   500
      Width           =   1500
   End
   Begin VB.CommandButton Monochrome
      Caption         =   "button"
      Height          =   300
      Left            =   100
      TabIndex        =   2
      Top             =   900
      Width           =   1500
   End
End
Attribute VB_Name = "F"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mClicks As Long

Private Sub Checked_Click()
    mClicks = mClicks + 1
End Sub

Public Function Ask() As String
    Checked.Value = 1
    Ask = Checked & " " & Color & " " & Color.Text & " " & Monochrome.Caption & " " & mClicks & " " & Gray
End Function
