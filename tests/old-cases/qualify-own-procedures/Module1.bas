Attribute VB_Name = "Module1"
Option Explicit
Dim H As Long

Private Sub SetH()
  H = 4
End Sub

Private Function Five() As Long
  Five = 5
End Function

Function Main() As Long
  Module1.SetH
  Main = H + Module1.Five
End Function
