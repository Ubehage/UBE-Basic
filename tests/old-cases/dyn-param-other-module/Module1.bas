Attribute VB_Name = "Module1"
Option Explicit
Function Main() As Long
  Dim A() As Long
  Fill A, 4
  Module2.Fill P, 10
  Main = (Module2.Total(A) * 100) + Total(Module2.P)
End Function