Function Main() As Long
  Dim A() As Long
  Dim I As Long
  Dim R As Long
  ReDim A(1 To 1000)
  For R = 1 To 20000
    For I = 1 To 1000
      A(I) = A(I) + 1
    Next I
  Next R
  If A(1000) = 20000 Then Main = 1
End Function
