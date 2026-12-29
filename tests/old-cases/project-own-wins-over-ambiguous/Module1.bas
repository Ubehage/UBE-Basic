Attribute VB_Name = "Module1"
Option Explicit
Dim G As Long

Sub S()
  G = 3
End Sub

Function Main() As Long
  S
  Main = G
End Function
