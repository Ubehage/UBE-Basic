Type TA
  L As Long
  I As Integer
End Type
Function Main() As Long
  Dim X As TA
  Dim K As Long
  X.L = 6
  X.I = 2
  For K = X.I To X.L Step X.I
    Main = Main + K
  Next K
  If X.L * X.I > 10 Then Main = Main + X.L * X.I
  Select Case X.L
    Case X.I To 5
      Main = 0
    Case 6
      Main = Main + 25
  End Select
End Function
