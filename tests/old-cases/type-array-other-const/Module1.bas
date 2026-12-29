Attribute VB_Name = "Module1"
Option Explicit
Type TK
  V(K) As Long
End Type
Function Main() As Long
  Dim R As TK
  Main = Len(R) * 10 + UBound(R.V)
End Function
