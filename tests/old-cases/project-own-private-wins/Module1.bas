Attribute VB_Name = "Module1"
Option Explicit
Dim Seen As Long

Private Sub Dup()
  Seen = 1
End Sub

Function Main() As Long
  Dup
  Main = Seen * 10 + Other
End Function
