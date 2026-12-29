Function Main() As Long
  On Error Resume Next
  Dim X As Long
  If 1 \ X = 0 Then
    Main = 1
  Else
    Main = 100
  End If
  Main = Main + Err.Number
End Function
