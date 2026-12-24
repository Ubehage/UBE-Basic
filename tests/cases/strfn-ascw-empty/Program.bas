Function Main() As Long
  On Error Resume Next
  Dim S As String
  Dim N As Long
  N = 7
  N = AscW(S)
  If Err.Number = 5 And N = 7 Then Main = 1
End Function
