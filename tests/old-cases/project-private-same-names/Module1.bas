Attribute VB_Name = "Module1"
Option Explicit
Public G As Long

Private Sub S()
  G = G + 1
End Sub

Function Main() As Long
  S
  T
  Main = G
End Function
