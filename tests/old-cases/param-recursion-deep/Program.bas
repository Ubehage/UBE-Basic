Function Depth(ByVal N As Long) As Long
  On Error Resume Next
  Depth = N
  Depth = Depth(N + 1)
End Function
Function Main() As Long
  On Error Resume Next
  If Depth(1) > 100000 Then Main = 1
End Function
