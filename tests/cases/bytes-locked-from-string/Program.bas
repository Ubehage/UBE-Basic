Private Sub Change(ByRef Value As Byte, B() As Byte)
  On Error Resume Next
  B = "xyz"
  Value = 9
End Sub

Function Main() As Long
  On Error Resume Next
  Dim B() As Byte
  B = "ab"
  Change B(1), B
  If (Err.Number <> 10) Or (UBound(B) <> 3) Or (B(1) <> 9) Then Exit Function
  Main = 1
End Function
