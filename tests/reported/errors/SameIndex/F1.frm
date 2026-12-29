VERSION 5.00
Begin VB.Form F1
   Caption         =   "Two elements with Index 1"
   ClientHeight    =   1500
   ClientWidth     =   3000
   Begin VB.CommandButton a
      Caption         =   "one"
      Height          =   400
      Index           =   1
      Left            =   0
      Top             =   0
      Width           =   900
   End
   Begin VB.CommandButton a
      Caption         =   "two"
      Height          =   400
      Index           =   1
      Left            =   1000
      Top             =   0
      Width           =   900
   End
End
Attribute VB_Name = "F1"
Attribute VB_PredeclaredId = True
Option Explicit
