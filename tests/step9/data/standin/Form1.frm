VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "early"
   ClientHeight    =   900
   ClientLeft      =   600
   ClientTop       =   600
   ClientWidth     =   3600
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Height          =   345
      Left            =   120
      Top             =   120
      Width           =   3000
   End
End
Attribute VB_Name = "Form1"
Attribute VB_PredeclaredId = True
Option Explicit
Public Act As Integer
Private Sub Form_Initialize()
    Act = 99
End Sub
Private Sub Data1_Validate(Action As Integer, Save As Integer)
    If Act <> 99 Then Action = Act
End Sub
