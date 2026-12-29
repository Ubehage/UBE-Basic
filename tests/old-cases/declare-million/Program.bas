Declare Function MulDiv Lib "kernel32" (ByVal a As Long, ByVal b As Long, ByVal c As Long) As Long
Function Main() As Long
  Dim I As Long
  Dim N As Long
  For I = 1 To 1000000
    N = N + MulDiv(I, 2, I)
  Next I
  If N = 2000000 Then Main = 42
End Function
