Function Main() As Long
  Dim X As Long, Y As Long
  Dim I As Long
  For I = 1 To 5
    Select Case I
      Case 1, 3, 5
        Y = Y + I
      Case Else
        Y = Y + 2
    End Select
  Next
  Main = Y
End Function
