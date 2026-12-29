Dim Calls As Long
Function F() As Long
  Err.Raise 9
End Function
Sub S(ByVal V As Long)
  On Error Resume Next
  Calls = Calls + 1
End Sub
Function Main() As Long
  On Error Resume Next
  S F()
  Main = Calls + 100
End Function
