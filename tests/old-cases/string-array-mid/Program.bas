Function Main() As Long
  Dim A(2) As String
  A(2) = "xy!"
  Mid$(A(2), 1, 1) = "Z"
  Mid(A(2), 3) = "?"
  If A(2) = "Zy?" And Mid$(A(2), 2, 1) = "y" And Left$(A(2), 2) = "Zy" Then Main = 1
End Function
