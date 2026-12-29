Function Main() As Long
  Dim X As Long, Y As Long
  If 1 = 1 Then
    X = 1
    If 2 = 3 Then
      X = 2
    Else
      If 4 = 4 Then Y = 5
    End If
  End If
  Main = X + Y
End Function
