Attribute VB_Name = "Module1"
Option Explicit
Public A(Module2.N) As Long
Function Main() As Long
  A(Module2.N) = 2
  Main = UBound(A) * 10 + A(5) + UBound(Module2.B)
End Function
