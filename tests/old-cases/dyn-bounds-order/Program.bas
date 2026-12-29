Private Calls As String

Function Mark(ByVal N As Long) As Long
  Calls = Calls & N
  Mark = N
End Function

Function Main() As Long
  Dim A() As Long
  ReDim A(Mark(1) To Mark(5), Mark(2) To Mark(3))
  If Calls = "1523" And UBound(A, 1) = 5 Then Main = 1
End Function
