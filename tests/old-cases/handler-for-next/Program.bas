Function Main() As Long
  Dim B As Byte
  Dim N As Long
  On Error GoTo Fail
  For B = 250 To 255
    N = N + 1
  Next B
  Main = Main + B + N - 6 + 100
  Exit Function
Fail:
  Main = Err.Number - 6
  Resume Next
End Function
