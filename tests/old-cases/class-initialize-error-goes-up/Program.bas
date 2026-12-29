'An error in Class_Initialize reaches the caller of New like any call, and the variable stays Nothing (VB6).
Function Main() As Long
  Dim C As Class1
  On Error GoTo Caught
  Set C = New Class1
  Main = 5
  Exit Function
Caught:
  Main = 100 + Err.Number
  If (C Is Nothing) Then Main = Main + 10
End Function
