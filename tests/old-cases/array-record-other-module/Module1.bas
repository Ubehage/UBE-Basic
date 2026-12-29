Attribute VB_Name = "Module1"
Option Explicit
Function Main() As Long
  R(1).L = 4
  Module2.R(2).B = 2
  Main = Module2.R(1).L + R(2).B + Len(R(0))
End Function
