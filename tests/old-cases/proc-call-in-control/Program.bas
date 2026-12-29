Function Main() As Long
  Dim I As Long, Y As Long
  If Five() = 5 Then Y = Y + 1
  Do While Y < Five
    Y = Y + 1
  Loop
  For I = 1 To Five Step Five \ 5
    Y = Y + 1
  Next
  Select Case Five
    Case Five
      Y = Y + 10
  End Select
  Main = Y
End Function
Function Five() As Long
  Five = 5
End Function
