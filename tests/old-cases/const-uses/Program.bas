Const LAST = 6
Const SEVEN As Long = 7

Function Times(ByVal A As Long, ByVal B As Long) As Long
  Times = A * B
End Function

Function Main() As Long
  Dim I As Long
  Dim N As Long
  For I = 1 To LAST
    N = N + 1
  Next
  Select Case N
    Case LAST
      If N = LAST Then Main = Times(LAST, SEVEN)
  End Select
End Function
