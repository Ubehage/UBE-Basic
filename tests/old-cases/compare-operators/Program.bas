Function Main() As Long
  Dim S As String
  S = "m"
  If Not (S = "m" And S <> "n" And S < "n" And S <= "m" And S > "l" And S >= "m") Then Exit Function
  If S = "n" Or S <> "m" Or S < "m" Or S <= "l" Or S > "m" Or S >= "n" Then Exit Function
  Main = 1
End Function
