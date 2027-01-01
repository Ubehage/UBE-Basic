VERSION 5.00
Begin VB.Form Plate 
   Caption         =   "Plate"
   ClientHeight    =   900
   ClientLeft      =   600
   ClientTop       =   900
   ClientWidth     =   3000
   LinkTopic       =   "Form1"
   ScaleHeight     =   900
   ScaleWidth      =   3000
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox Text1 
      Height          =   315
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   2700
   End
End
Attribute VB_Name = "Plate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Changes As Long

Private Sub Text1_Change()
    Changes = Changes + 1
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Tell gTell, 4, App.ThreadID
End Sub
