Function Main() As Long
  Dim I As Long
  Dim X As Long
  Dim N As Long
  On Error GoTo Fail
  For I = 1 To 1000000
    X = 1 \ X
  Next I
  If N = 1000000 Then Main = 42
  Exit Function
Fail:
  N = N + 1
  Resume Next
End Function
