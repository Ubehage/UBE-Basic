Attribute VB_Name = "Module1"
Option Explicit
Function Main() As Long
  Module2.A(2) = 4
  A(3) = 5
  Main = Module2.A(2) + A(3) + UBound(Module2.A) + UBound(A)
End Function
