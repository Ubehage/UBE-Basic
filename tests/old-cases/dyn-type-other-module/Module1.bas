Attribute VB_Name = "Module1"
Option Explicit
Function Main() As Long
  Dim T As TP
  ReDim G.V(1 To 3)
  G.V(3) = "abc"
  T = G
  G.V(3) = ""
  Main = Len(T.V(3)) + UBound(Module2.G.V) + Len(T)
End Function
