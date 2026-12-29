Function Main() As Long
  Dim I As Long
  Dim J As Long
  For I = 1 To 10
    For J = 1 To 10
      Do
        If I * J = 6 Then
          If J = 3 Then GoTo Found
        End If
        Exit Do
      Loop
    Next J
  Next I
  Main = 99
  Exit Function
Found:
  Main = I * 10 + J
End Function
