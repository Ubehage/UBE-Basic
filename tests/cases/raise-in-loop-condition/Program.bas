Dim Count As Long
Function More() As Boolean
  Count = Count + 1
  If Count = 3 Then Err.Raise 9
  More = True
End Function
Function Main() As Long
  On Error Resume Next
  Do While More()
  Loop
  Main = Count
End Function
