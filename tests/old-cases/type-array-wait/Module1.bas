Attribute VB_Name = "Module1"
Option Explicit
Public Const J As Long = 3
Type TK
  V(K) As Long
End Type
Dim G(1) As TK
Function Main() As Long
  Dim R As TK
  G(1).V(4) = 2
  Main = (VarPtr(G(1)) - VarPtr(G(0))) * 100 + UBound(R.V) * 10 + G(1).V(4)
End Function
