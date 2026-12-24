'An error that leaves Class_Terminate ends the program, even with a handler in the caller (VB6: fatal).
Function Main() As Long
  Dim C As Class1
  On Error GoTo Caught
  Set C = New Class1
  Set C = Nothing
  Main = 5
  Exit Function
Caught:
  Main = 100 + Err.Number
End Function
