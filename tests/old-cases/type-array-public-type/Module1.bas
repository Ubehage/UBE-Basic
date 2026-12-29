Attribute VB_Name = "Module1"
Option Explicit
Function Main() As Long
  Dim Q As TP
  R.V(2) = 3
  Q.V(3) = 100
  Main = Module2.R.V(2) + Len(R) + Q.V(3) + UBound(Q.V) * 1000
End Function
