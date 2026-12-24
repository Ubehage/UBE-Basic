Function Main() As Long
  On Error Resume Next
  Dim I As Long
  Dim N As Long
  Dim X As Long
  For I = 1 To 1000000
    X = 1 \ X
    If WasError Then N = N + 1
    If Err = 11 Then Err.Clear
  Next I
  If N = 1000000 Then Main = 7
End Function
