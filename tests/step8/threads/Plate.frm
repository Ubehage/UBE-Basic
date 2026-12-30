VERSION 5.00
Begin VB.Form Plate 
   Caption         =   "Plate"
   ClientHeight    =   1000
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3000
   ScaleHeight     =   1000
   ScaleWidth      =   3000
   Begin VB.Timer Closer 
      Enabled         =   0   'False
      Left            =   100
      Top             =   100
   End
End
Attribute VB_Name = "Plate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Closer_Timer()
    Unload Me
End Sub
