VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FrShape"
Option Explicit
Public Width As Double
Public Tag As Single
Private mH As Single
Private mList(1 To 2) As Double

Public Property Get Height() As Single
    Height = mH
End Property

Public Property Let Height(ByVal V As Single)
    mH = V
    mList(2) = V
End Property

Public Function Area(Optional ByVal Scale2 As Double = 1) As Double
    Area = Width * mH * Scale2 + mList(1)
End Function
