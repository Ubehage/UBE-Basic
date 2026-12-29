Function Main() As Long
  Dim S As String
  S = "abcdef"
  Mid$(S, 1, 2147483647) = "XY"
  Mid$(S, 5, 9223372036854775807) = "QRSTU"
  If S = "XYcdQR" And Err.Number = 0 Then Main = 1
End Function
