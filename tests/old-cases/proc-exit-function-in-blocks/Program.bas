Function A() As Long
  Dim I As Long
  For I = 1 To 10
    A = I
    If I = 3 Then Exit Function
  Next
  A = 100
End Function
Function B() As Long
  Do
    Select Case B
      Case 1
        Exit Function
    End Select
    B = B + 1
  Loop
End Function
Function Main() As Long
  Main = A + B
End Function
