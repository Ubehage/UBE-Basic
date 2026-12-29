Attribute VB_Name = "Module1"
Option Explicit
Function Main() As Long
  G = 0
  Inc Module2.G
  Main = G
End Function
