'An error inside a running handler goes up to the caller's handler (VB6).
Private Function Inner() As Long
  Dim X As Long
  On Error GoTo Fail
  X = 1 \ X
  Exit Function
Fail:
  Inner = 50
  X = 300 * 300 * 300 * 300 * 300
  Inner = 60
End Function

Function Main() As Long
  On Error GoTo Caught
  Main = Inner()
  Main = Main + 1
  Exit Function
Caught:
  Main = 100 + Err.Number
End Function
