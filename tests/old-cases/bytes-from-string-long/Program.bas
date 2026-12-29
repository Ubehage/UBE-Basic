Function Main() As Long
  Dim B() As Byte
  Dim S As String
  S = String$(10000000, "a") & "b"
  B = S
  If (UBound(B) <> 20000001) Or (B(20000000) <> 98) Or (B(19999998) <> 97) Then Exit Function
  Main = 1
End Function
