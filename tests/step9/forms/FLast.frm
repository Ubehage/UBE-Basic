VERSION 5.00
Begin VB.Form FLast 
   Caption         =   "Last"
   ClientHeight    =   1500
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3000
   LinkTopic       =   "FLast"
   ScaleHeight     =   1500
   ScaleWidth      =   3000
   StartUpPosition =   3  'Windows Default
End
Attribute VB_Name = "FLast"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Paint()
    Out "FLast.Paint, after Main"
    CloseLater Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Out "FLast.Unload"
End Sub

Private Sub Form_Load()
    Ev "FLast.Load"
End Sub
