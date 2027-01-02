VERSION 5.00
Begin VB.Form FShown 
   Caption         =   "Shown"
   ClientHeight    =   900
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3600
   LinkTopic       =   "Form1"
   ScaleHeight     =   900
   ScaleWidth      =   3600
   Begin VB.TextBox txtName 
      DataField       =   "Name"
      Height          =   330
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   3000
   End
End
Attribute VB_Name = "FShown"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Wrong As Long, Number As Long

Private Sub txtName_Change()
    If Val(Tag) <> 0 Then If App.ThreadID <> Val(Tag) Then Wrong = Wrong + 1
    AtomicExchange Seen(Number), Val(Mid$(txtName.Text, 6))
End Sub
