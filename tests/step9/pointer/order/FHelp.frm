VERSION 5.00
Begin VB.Form FHelp 
   Caption         =   "Closes the message box"
   ClientHeight    =   600
   ClientLeft      =   7500
   ClientTop       =   6900
   ClientWidth     =   3000
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   300
      Left            =   120
      Top             =   120
   End
End
Attribute VB_Name = "FHelp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Timer1_Timer()
    Timer1.Enabled = False
    PressEnter
End Sub
