Declare Function MulDiv Lib "kernel32" (ByVal a As Long, ByVal b As Long, ByVal c As Long) As Long
Declare Function MulDivI Lib "kernel32" Alias "MulDiv" (ByVal a As Integer, ByVal b As Byte, ByVal c As Boolean) As Integer
Function Main() As Long
  If (MulDiv(100, 7, 3) = 233) And (MulDiv(-100, 7, 3) = -233) And (MulDivI(100, 7, True) = -700) Then Main = 1
End Function
