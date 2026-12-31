VERSION 5.00
Begin VB.Form FNames 
   Caption         =   "Names"
   ClientHeight    =   2400
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   2400
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtName 
      Height          =   375
      Left            =   240
      TabIndex        =   1
      Text            =   "Text"
      Top             =   240
      Width           =   2535
   End
   Begin VB.CommandButton cmdGo 
      Caption         =   "Go"
      Height          =   495
      Left            =   240
      TabIndex        =   0
      Top             =   960
      Width           =   1215
   End
End
Attribute VB_Name = "FNames"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private WithEvents Ticker As Clock
Private Total As Long

Private Sub Ticker_Tick(ByVal Count As Long)
    Total = Total + Count
    txtName.Text = Total & " " & Greeting
End Sub


