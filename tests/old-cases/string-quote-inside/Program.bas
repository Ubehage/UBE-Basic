Function Main() As Long
  Dim S As String
  Dim P As LongPtr
  S = "a""b"
  P = PeekLongPtr(VarPtr(S))
  If PeekInteger(P) = 97 And PeekInteger(P + 2) = 34 And PeekInteger(P + 4) = 98 And PeekInteger(P + 6) = 0 Then Main = 1
End Function
