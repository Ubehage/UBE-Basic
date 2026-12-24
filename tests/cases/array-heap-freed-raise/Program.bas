Function Use() As Long
  Dim A(15000000) As Long
  A(1) = 1
  Err.Raise 5
  Use = 7
End Function
Function Main() As Long
  On Error Resume Next
  Dim I As Long, S As Long, X As Long
  For I = 1 To 50
    X = Use()
    If Err = 5 Then S = S + 1
    Err.Clear
  Next I
  Main = S
End Function
