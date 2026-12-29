Private Big As Long128

Function Twice(ByVal X As Long128) As Long128
  On Error Resume Next
  Twice = X * 2
End Function

Sub AddOne(Y As Long128)
  On Error Resume Next
  Y = Y + 1
End Sub

Function Main() As Long
  On Error Resume Next
  Dim A As Long128
  Dim R As Long

  Big = 85070591730234615865843651857942052863
  A = Twice(Big)
  If (A = 170141183460469231731687303715884105726) Then R = (R + 1)
  AddOne A
  If (A = 170141183460469231731687303715884105727) Then R = (R + 2)
  AddOne Big
  If (Big = 85070591730234615865843651857942052864) Then R = (R + 4)
  A = Twice(Big)
  If (A = 0) Then R = (R + 8)
  Main = R
End Function
