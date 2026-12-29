VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "VP"
Option Explicit
Private mY As Variant

Property Get Y() As Variant
  Y = mY
End Property

Property Let Y(ByVal X As Variant)
  mY = X
End Property

Property Get G() As Variant
  G = 1
End Property
