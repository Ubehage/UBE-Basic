Function Main() As Long
  Dim S As String
  Dim P As LongPtr
  S = "Aé€😀"
  P = PeekLongPtr(VarPtr(S))
  If Len(S) <> 5 Then Exit Function
  If PeekInteger(P) <> 65 Or PeekInteger(P + 2) <> 233 Or PeekInteger(P + 4) <> 8364 Then Exit Function
  If PeekInteger(P + 6) <> -10179 Or PeekInteger(P + 8) <> -8704 Or PeekInteger(P + 10) <> 0 Then Exit Function
  Main = 1
End Function
