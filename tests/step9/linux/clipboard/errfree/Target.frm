VERSION 5.00
Begin VB.Form Target
   Caption         =   "Target"
   ClientHeight    =   4500
   ClientLeft      =   6000
   ClientTop       =   900
   ClientWidth     =   4500
   StartUpPosition =   0  'Manual
   Begin VB.PictureBox Auto
      AutoSize        =   -1  'True
      Height          =   960
      Left            =   150
      OLEDropMode     =   2  'Automatic
      Top             =   1200
      Width           =   960
   End
   Begin VB.TextBox Txt
      Height          =   300
      Left            =   150
      OLEDropMode     =   2  'Automatic
      TabIndex        =   0
      Text            =   "abc"
      Top             =   750
      Width           =   3000
   End
   Begin VB.PictureBox Pic
      AutoRedraw      =   -1  'True
      Height          =   960
      Left            =   1800
      Top             =   1200
      Width           =   960
   End
   Begin VB.Label Lab
      BackColor       =   &H0080FF80&
      Caption         =   "drop here"
      Height          =   450
      Left            =   150
      OLEDropMode     =   1  'Manual
      Top             =   150
      Width           =   1500
   End
End
Attribute VB_Name = "Target"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Lab_OLEDragDrop(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
    Told1 "dropped, allowed " & Effect
    Tell Data
    If Effect And 1 Then Effect = 1
End Sub

Private Sub Txt_Change()
    Told1 "Txt [" & Quote(Txt.Text) & "]"
End Sub

Private Sub Auto_Change()
    Told1 "Auto " & Looks(Auto.Picture)
End Sub
