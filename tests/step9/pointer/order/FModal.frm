VERSION 5.00
Begin VB.Form FModal 
   Caption         =   "Modal"
   ClientHeight    =   1200
   ClientLeft      =   7500
   ClientTop       =   4500
   ClientWidth     =   3000
   Begin VB.Timer Timer1 
      Interval        =   200
      Left            =   120
      Top             =   120
   End
End
Attribute VB_Name = "FModal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Timer1_Timer()
    Unload Me
End Sub
