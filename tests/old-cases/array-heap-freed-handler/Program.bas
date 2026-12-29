Function Use() As Long
  Dim A(15000000) As Long
  Dim Z As Long
  On Error GoTo Failed
  A(1) = 1 \ Z
  Exit Function
Failed:
  Use = 1
End Function
Function Main() As Long
  Dim I As Long, S As Long
  For I = 1 To 50
    S = S + Use()
  Next I
  Main = S + Err * 1000
End Function
