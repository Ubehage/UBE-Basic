Private Seen As Long

Sub Change(S As String)
  Mid$(S, 1, 1) = "Z"
End Sub

Sub Keep(ByVal S As String)
  Mid$(S, 1, 1) = "Z"
  If S = "Zbc" Then Seen = 4
End Sub

Function Main() As Long
  Dim S As String
  S = "abc"
  Keep S
  If S = "abc" Then Main = Main + 1
  Change S
  If S = "Zbc" Then Main = Main + 2
  Main = Main + Seen
End Function
