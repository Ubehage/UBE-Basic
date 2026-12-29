Dim E As Long

Sub Hold(A() As Long, X As Long)
  On Error Resume Next
  ReDim A(2)
  E = Err
  X = 9
End Sub

Function Main() As Long
  On Error Resume Next
  Dim A() As Long
  ReDim A(1 To 2)
  Hold A, A(1)
  Main = (E * 100) + (UBound(A) * 10) + A(1)
End Function