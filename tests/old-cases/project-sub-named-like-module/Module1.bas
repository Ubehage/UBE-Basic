Attribute VB_Name = "Module1"
Option Explicit
Dim G As Long

Sub Module2()
  G = 6
End Sub

Function Main() As Long
  Module2
  Main = G
End Function
