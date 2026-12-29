Function Main() As Long
  Dim S As String
  Dim P As LongPtr
  Dim Index As Long
  Dim Same As Long
  S = String$(32000000, 65) & "B"
  P = StrPtr(S)
  If (PeekInteger(P + 64000000) <> 66) Or (PeekInteger(P + 64000002) <> 0) Then Exit Function
  For Index = 1 To 10000000
    If StrPtr(S) = P Then Same = Same + 1
  Next Index
  If Same = 10000000 Then Main = 1
End Function
