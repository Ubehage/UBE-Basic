VERSION 5.00
Begin VB.Form Own 
   Caption         =   "A form of the program"
   ClientHeight    =   1200
   ClientWidth     =   4200
   ScaleHeight     =   1200
   ScaleWidth      =   4200
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer Closer 
      Interval        =   2500
      Left            =   3600
      Top             =   600
   End
End
Attribute VB_Name = "Own"
Attribute VB_PredeclaredId = True
Option Explicit

Private Sub Closer_Timer()
    Unload Me
End Sub
