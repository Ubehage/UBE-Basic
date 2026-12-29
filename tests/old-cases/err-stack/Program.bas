Sub Deeper()
  On Error Resume Next
  Deeper
End Sub
Function Main() As Long
  Deeper
  Main = Err.Number
End Function
