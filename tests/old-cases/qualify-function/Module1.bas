Attribute VB_Name = "Module1"
Option Explicit
Function Main() As Long
  Main = Module2.F + Module2.F() + Module2.Twice(3) + Module2.Twice(Module2.F - 4) - 6
End Function
