VERSION 5.00
Begin VB.Form FTurns 
   Caption         =   "Turns"
   ClientHeight    =   1200
   ClientLeft      =   60
   ClientTop       =   600
   ClientWidth     =   3600
   ScaleHeight     =   1200
   ScaleWidth      =   3600
   Begin VB.TextBox Felt 
      Height          =   495
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   1215
   End
   Begin VB.HScrollBar Bar 
      Height          =   255
      Left            =   240
      Max             =   1000
      TabIndex        =   1
      Top             =   840
      Width           =   1215
   End
End
Attribute VB_Name = "FTurns"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Felt_Change()
    Felt.Text = CStr(Val(Felt.Text) + 1)
End Sub

Private Sub Bar_Change()
    Bar.Value = (Bar.Value + 1) Mod 1000
End Sub

Public Sub Begin(ByVal Which As Long)
    If Which = 0 Then Felt.Text = "1" Else Bar.Value = 1
End Sub
