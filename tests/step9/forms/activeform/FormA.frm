VERSION 5.00
Begin VB.Form FormA 
   Caption         =   "Active form A"
   ClientHeight    =   1500
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3600
   LinkTopic       =   "FormA"
   ScaleHeight     =   1500
   ScaleWidth      =   3600
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox One 
      Height          =   300
      Left            =   120
      TabIndex        =   0
      Text            =   "one"
      Top             =   120
      Width           =   3000
   End
   Begin VB.TextBox Two 
      Height          =   300
      Left            =   120
      TabIndex        =   1
      Text            =   "two"
      Top             =   600
      Width           =   3000
   End
End
Attribute VB_Name = "FormA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Activate()
    Heard "A Activate"
End Sub

Private Sub Form_Deactivate()
    Heard "A Deactivate"
End Sub

Private Sub One_GotFocus()
    Heard "A.One Got"
End Sub

Private Sub One_LostFocus()
    Heard "A.One Lost"
End Sub

Private Sub Two_GotFocus()
    Heard "A.Two Got"
End Sub

Private Sub Two_LostFocus()
    Heard "A.Two Lost"
End Sub
