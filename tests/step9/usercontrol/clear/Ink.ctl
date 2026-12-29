VERSION 5.00
Begin VB.UserControl Ink
   BackStyle       =   0  'Transparent
   HitBehavior     =   2  'Use Paint
   Windowless      =   -1  'True
   ClientHeight    =   1500
   ClientWidth     =   1500
   ScaleHeight     =   100
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   100
End
Attribute VB_Name = "Ink"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public Event Click()
Public Event MouseMove(X As Single, Y As Single)
' Only what it draws is there.
Private mTurn As Long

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

Public Property Get Handle() As LongPtr
    Handle = hWnd
End Property

Private Sub UserControl_Click()
    RaiseEvent Click
End Sub
