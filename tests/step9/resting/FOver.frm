VERSION 5.00
Begin VB.Form FOver 
   BorderStyle     =   0  'None
   Caption         =   "Over"
   ClientHeight    =   3000
   ClientLeft      =   3000
   ClientTop       =   3000
   ClientWidth     =   3000
   ScaleHeight     =   200
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   200
   ShowInTaskbar   =   0   'False
End
Attribute VB_Name = "FOver"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Note "FOver.move", Button, X, Y
End Sub

Private Sub Form_MouseEnter()
    Note1 "FOver.enter"
End Sub

Private Sub Form_MouseLeave()
    Note1 "FOver.leave"
End Sub
