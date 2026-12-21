VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Holder"
Option Explicit
Public V As Variant

Public Sub Grow()
  ReDim Me.V(2)
End Sub
