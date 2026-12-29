Function Main() As Long
  Dim S As String
  On Error Resume Next
  Main = 5
  Main = PeekLong(S)
  If (Err.Number = 13) Then Main = 13
End Function
