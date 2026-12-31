VERSION 5.00
Begin VB.UserControl Meter 
   ClientHeight    =   500
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2500
   ScaleHeight     =   500
   ScaleWidth      =   2500
End
Attribute VB_Name = "Meter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public Event Changed(ByRef Value As Long)
Private mValue As Long

Public Property Get Value() As Long
    Value = mValue
End Property

Public Property Let Value(ByVal NewValue As Long)
    RaiseEvent Changed(NewValue)
    mValue = NewValue
    PropertyChanged "Value"
    Refresh
End Property

Public Sub Give(A() As Long, V As Variant)
    A(1) = A(1) * 10
    V = "given"
End Sub

Private Sub UserControl_Paint()
    Line (0, 0)-(mValue * 30, ScaleHeight), vbBlue, BF
    CurrentX = 0: CurrentY = 0
    Print "value"; mValue
End Sub
