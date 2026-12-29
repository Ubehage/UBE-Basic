Attribute VB_Name = "Module1"
Option Explicit
Function Main() As Long
  Dim X As TP
  X = Module2.Get5()
  Bump X
  Main = X.L + Get5().L + PM.L
End Function
