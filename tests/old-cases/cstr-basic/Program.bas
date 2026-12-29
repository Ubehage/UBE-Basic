Function Main() As Long
  Dim B As Byte
  Dim Q As LongLong
  B = 200
  Q = 9223372036854775807
  Main = Len(CStr(42)) + Len(CStr(-7)) * 10 + Len(CStr(Q)) * 100
  If (CStr(B) <> "200") Or (CStr(-7) <> "-7") Or (CStr(0) <> "0") Or (CStr(Q) <> "9223372036854775807") Then Main = -1
  If (CStr(-Q - 1) <> "-9223372036854775808") Or (CStr(B * 3) & "x" <> "600x") Then Main = -2
End Function
