VERSION 5.00
Begin VB.UserControl Asks
   BackStyle       =   0  'Transparent
   HitBehavior     =   0  'None
   ClientHeight    =   1500
   ClientWidth     =   1500
   ScaleHeight     =   100
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   100
End
Attribute VB_Name = "Asks"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public Event Click()
Public Event MouseMove(X As Single, Y As Single)
' It decides itself where it is hit: the left half yes, a strip in the middle only when nothing else is.
Private Sub UserControl_HitTest(X As Single, Y As Single, HitResult As Integer)
    If X < 40 Then HitResult = vbHitResultHit Else If X < 60 Then HitResult = vbHitResultClose
End Sub

Private Sub UserControl_Paint()
    Line (0, 0)-(99, 99), vbGreen, B
    Line (40, 0)-(40, 99), vbGreen
    Line (60, 0)-(60, 99), vbGreen
End Sub

Private Sub UserControl_Click()
    RaiseEvent Click
End Sub
