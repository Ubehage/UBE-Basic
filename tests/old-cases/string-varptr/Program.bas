Function Main() As Long
  Dim S As String
  Dim Before As LongPtr
  Before = PeekLongPtr(VarPtr(S))
  S = "x"
  If Before = 0 And PeekLongPtr(VarPtr(S)) <> 0 Then Main = 1
End Function
