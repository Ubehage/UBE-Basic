Attribute VB_Name = "Program"
' A store with arguments into a member of the object an element of an array of Variants holds (V(0).W("x") = 2)
' is not built yet; 0.0.289 before its review said "W is no Variant field of the object".
Option Explicit
Sub Main()
  Dim V(1) As Variant
  Set V(0) = New Kid
  V(0).W("x") = 2
End Sub
