Function Two() As Long
  On Error Resume Next
  Dim A(15000000) As Long
  Dim B(15000000) As Long
  Two = 1
End Function
Function One() As Long
  On Error Resume Next
  Dim A(15000000) As Long
  One = 1
End Function
Function Main() As Long
  On Error Resume Next
  Dim I As Long, F As Long, X As Long
  For I = 1 To 20
    X = Two()
    If Err = 7 Then F = F + 1
    Err.Clear
  Next I
  Main = F * 100 + One() + Err * 10
End Function
