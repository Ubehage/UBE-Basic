Function Main() As Long
  Dim B() As Byte
  Dim S As String
  B = "ab"
  If (LBound(B) <> 0) Or (UBound(B) <> 3) Then Exit Function
  If (B(0) <> 97) Or (B(1) <> 0) Or (B(2) <> 98) Or (B(3) <> 0) Then Exit Function
  S = ChrW$(8364) & "A"
  B = S
  If (UBound(B) <> 3) Or (B(0) <> 172) Or (B(1) <> 32) Or (B(2) <> 65) Or (B(3) <> 0) Then Exit Function
  ReDim B(5 To 9)
  B = "q" & S
  If (LBound(B) <> 0) Or (UBound(B) <> 5) Or (B(0) <> 113) Or (B(4) <> 65) Then Exit Function
  If (S <> ChrW$(8364) & "A") Then Exit Function
  If (Err.Number = 0) Then Main = 1
End Function
