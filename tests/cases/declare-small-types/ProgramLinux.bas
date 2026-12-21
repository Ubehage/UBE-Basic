' Linux's version (Linux has no kernel32's MulDiv): libc's div(a, b) gives the quotient in its result's low 32 bits
' (700 / 3 = 233, -700 / 3 = -233), and abs takes an int: an Integer -700 reaches it as -700 (abs 700), a Byte 200
' as 200 (not -56: abs 200), True as -1 (abs 1); div(Integer 700, Boolean True) is -700 as an Integer result.
Declare Function DivL Lib "libc.so.6" Alias "div" (ByVal a As Long, ByVal b As Long) As Long
Declare Function DivI Lib "libc.so.6" Alias "div" (ByVal a As Integer, ByVal b As Boolean) As Integer
Declare Function AbsI Lib "libc.so.6" Alias "abs" (ByVal a As Integer) As Long
Declare Function AbsB Lib "libc.so.6" Alias "abs" (ByVal a As Byte) As Long
Declare Function AbsT Lib "libc.so.6" Alias "abs" (ByVal a As Boolean) As Long
Function Main() As Long
  Dim I As Integer
  Dim B As Byte
  I = -700
  B = 200
  If (DivL(700, 3) = 233) And (DivL(-700, 3) = -233) And (DivI(700, True) = -700) Then
    If (AbsI(I) = 700) And (AbsB(B) = 200) And (AbsT(True) = 1) Then Main = 1
  End If
End Function
