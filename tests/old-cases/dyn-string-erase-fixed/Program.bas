Function Main() As Long
  Dim T(1 To 3) As String
  T(1) = "a"
  T(3) = "ccc"
  Erase T
  Main = (UBound(T) * 10) + Len(T(1)) + Len(T(3))
End Function