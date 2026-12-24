Dim N As Long
Sub S()
  On Error Resume Next
  N = N + 1
  S
End Sub
Function Main() As Long
  On Error Resume Next
  S
  If N > 100000 Then Main = 1
End Function
