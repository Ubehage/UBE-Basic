Function Main() As Long
  Dim X As Long, I As Long, J As Long, N As Long, S As Long
  For I = 1 To 3
    J = 0
    Do While J < 2
      J = J + 1
      If J = 2 Then X = X + 4
    Loop
  Next
  Main = X
End Function
