Function Main() As Long
  Dim S As String
  Dim P As LongPtr
  S = "AB"
  P = StrPtr(S)
  If P <> PeekLongPtr(VarPtr(S)) Then Exit Function
  If PeekInteger(P) <> 65 Then Exit Function
  If PeekInteger(P + 2) <> 66 Then Exit Function
  If PeekInteger(P + 4) <> 0 Then Exit Function
  Main = 1
End Function
