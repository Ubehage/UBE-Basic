VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Holder"
Option Explicit
Public V As Variant
Public M As Long
Private mArr() As Long
Private mV As Variant

'Does nothing.
Public Sub DoIt()
End Sub

'Stores a value.
Property Let PL(ByVal X As Variant)
  mV = X
End Property

'Gives a number.
Property Get PGL() As Long
  PGL = 3
End Property

'Gives a copy of the class's array.
Property Get PGA() As Long()
  PGA = mArr
End Property

'Fills the class's array.
Public Sub Work()
  ReDim mArr(4)
End Sub
