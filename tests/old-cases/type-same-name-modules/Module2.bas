Attribute VB_Name = "Module2"
Option Explicit
Private Type TA
  B As Byte
End Type
Function Three() As Long
  Dim X As TA
  X.B = 3
  Three = X.B
End Function
