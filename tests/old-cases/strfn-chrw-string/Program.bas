Function Main() As Long
  Dim S As String
  On Error Resume Next
  S = ChrW$("A")
  Main = Err.Number
End Function
