VERSION 5.00
Begin VB.UserControl Ring
   BackStyle       =   0  'Transparent
   HitBehavior     =   2  'Use Paint
   Windowless      =   -1  'True
   ClientHeight    =   1500
   ClientWidth     =   1500
   ScaleHeight     =   100
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   100
End
Attribute VB_Name = "Ring"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
' Only what it draws is there. It is dragged with the mouse, which it keeps while a button is down.
Public Event Click()
Public Event Dragged(ByVal X As Long, ByVal Y As Long)
Private mTurn As Long
Private mDown As Boolean

Private Sub UserControl_Paint()
    DrawWidth = 8
    Circle (50, 50), 40, vbBlue
    CurrentX = 40: CurrentY = 40
    Print mTurn
End Sub

Public Sub Turn()
    mTurn = mTurn + 1
    Refresh
End Sub

Private Sub UserControl_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    mDown = True
End Sub

Private Sub UserControl_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If mDown Then RaiseEvent Dragged(X, Y)
End Sub

Private Sub UserControl_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    mDown = False
End Sub

Private Sub UserControl_Click()
    RaiseEvent Click
End Sub
