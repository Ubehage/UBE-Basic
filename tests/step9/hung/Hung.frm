VERSION 5.00
Begin VB.Form HungForm 
   Caption         =   "Hung"
   ClientHeight    =   1500
   ClientLeft      =   600
   ClientTop       =   600
   ClientWidth     =   4000
   LinkTopic       =   "Form1"
   ScaleHeight     =   1500
   ScaleWidth      =   4000
   Begin VB.CommandButton Start 
      Caption         =   "Start"
      Height          =   375
      Left            =   240
      TabIndex        =   0
      Top             =   840
      Width           =   3000
   End
   Begin VB.Label Note 
      Caption         =   "..."
      Height          =   375
      Left            =   240
      TabIndex        =   1
      Top             =   240
      Width           =   3000
   End
End
Attribute VB_Name = "HungForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Pressed As Boolean

Private Sub Start_Click()
    Pressed = True
End Sub
