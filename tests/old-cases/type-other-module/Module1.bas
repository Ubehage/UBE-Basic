Attribute VB_Name = "Module1"
Option Explicit
Function Main() As Long
  Dim X As TP
  Dim Y As Module2.TP
  X.L = 1
  Y.L = 2
  PM.L = 4
  Module2.PM.B = 8
  Main = X.L + Y.L + PM.L + PM.B
End Function
