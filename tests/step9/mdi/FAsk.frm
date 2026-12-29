VERSION 5.00
Begin VB.Form FAsk
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Ask"
   ClientHeight    =   1200
   ClientLeft      =   60
   ClientTop       =   60
   ClientWidth     =   2400
   StartUpPosition =   1  'CenterOwner
   Begin VB.Timer Timer1
      Interval        =   600
      Left            =   120
      Top             =   120
   End
End
Attribute VB_Name = "FAsk"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub Timer1_Timer()
    Got "the dialog is open; active form " & Screen.ActiveForm.Name
    Shot "dialog over the MDI form"
    Timer1.Enabled = False
    Unload Me
End Sub
