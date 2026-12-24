Function Main() As Long
  On Error Resume Next
  Dim A(3) As Long, I As Long
  I = 4
  If A(I) = 0 Then
    Main = 1
  Else
    Main = 2
  End If
  Main = Err * 10 + Main
End Function
