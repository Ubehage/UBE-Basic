Attribute VB_Name = "Module1"
Option Explicit
Private Type TA
  L As Long
End Type
Function Main() As Long
  Dim X As TA
  X.L = 2
  Main = X.L + Three()
End Function
