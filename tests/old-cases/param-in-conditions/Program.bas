Function Inc(ByVal N As Long) As Long
  Inc = N + 1
End Function
Function Main() As Long
  Dim I As Long, Y As Long
  If Inc(1) = 2 Then Y = 1
  Do While Y < Inc(4)
    Y = Inc(Y)
  Loop
  For I = Inc(0) To Inc(2)
    Y = Y + 1
  Next
  Select Case Inc(Y)
    Case Inc(Inc(Inc(Inc(5))))
      Y = Y + 5
  End Select
  Main = Y
End Function
