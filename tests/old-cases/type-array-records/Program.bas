Const N As Long = 3
Type TV
  I As Integer
  V(1 To N) As Long
End Type
Type TB
  B(2) As Byte
  L As Long
End Type
Type TM
  M(1 To 2, 3) As Integer
End Type
Type TW
  C As Byte
  W As TV
End Type
Type TA
  B As Byte
  L As Long
End Type
Type TR
  I As Integer
  A(1 To 2) As TA
End Type
Sub Bump(X As Long)
  X = X + 1
End Sub
Function MakeV(ByVal A As Long) As TV
  MakeV.V(2) = A
End Function
Function MakeR(ByVal X As Long) As TR
  MakeR.A(2).L = X
End Function
Function Main() As Long
  Dim R As TR, T(1) As TR
  R.A(2).L = 5
  T(1).A(1).B = 7
  Main = R.A(2).L * 100 + T(1).A(1).B * 10 + VarPtr(T(1)) - VarPtr(T(0))
End Function
