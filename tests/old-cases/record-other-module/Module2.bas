Attribute VB_Name = "Module2"
Option Explicit
Public Type TP
  L As Long
End Type
Public PM As TP
Function Get5() As TP
  Get5.L = 5
  PM = Get5
End Function
Sub Bump(T As TP)
  T.L = T.L + 1
  PM.L = PM.L + 1
End Sub
