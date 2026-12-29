Attribute VB_Name = "Module1"
Option Explicit
Function Main() As Long
  ReDim Module2.A(1 To 3)
  Module2.A(2) = 4
  ReDim Preserve A(1 To 5)
  A(5) = 6
  Main = Module2.A(2) + A(5) + UBound(Module2.A) + Total()
End Function
