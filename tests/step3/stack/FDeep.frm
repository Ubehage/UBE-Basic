VERSION 5.00
Begin VB.Form FDeep 
   Caption         =   "Deep"
   ClientHeight    =   3000
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4500
   LinkTopic       =   "FDeep"
   ScaleHeight     =   3000
   ScaleWidth      =   4500
   StartUpPosition =   3  'Windows Default
End
Attribute VB_Name = "FDeep"
Attribute VB_PredeclaredId = True
Option Explicit
Public Depth As Long
Private Sub Form_Activate()
    Down "act"
End Sub
Public Sub Down(ByVal S As String)
    Down Left$(S, 3) & "x"
End Sub
Private Sub Form_Click()
    Down "click"
End Sub
