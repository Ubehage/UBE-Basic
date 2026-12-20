Attribute VB_Name = "Program"
Option Explicit

'A local Long constant from text in an operator, used in a store: the compiler hung on it until 0.0.282.
Function Main() As Long
  Const M As Long = "3" + 1
  Dim X As Long
  X = M
  Main = X
End Function
