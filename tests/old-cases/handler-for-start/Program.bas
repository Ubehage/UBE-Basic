Function Main() As Long
  Dim X As Long
  Dim I As Long
  On Error GoTo Fail
  For I = 1 To 10 \ X
    Main = Main + 1000
  Next I
  Main = Main + 5
  Exit Function
Fail:
  Main = 100
  Resume Next
End Function
