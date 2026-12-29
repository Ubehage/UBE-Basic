Function Main() As Long
  Dim X As Long
  Dim I As Long
  On Error GoTo Fail
  X = 1
  Do While 100 \ X > 0
    I = I + 1
    If I = 3 Then X = 0
  Loop
  Main = Main + I + 4
  Exit Function
Fail:
  Main = 100
  Resume Next
End Function
