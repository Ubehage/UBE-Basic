Function Main() As Long
  On Error Resume Next
  Dim N As Long
  Dim Start As Long
  N = 7
  N = InStr(Start, "abc", "a")
  If (Err.Number = 5) And (N = 7) Then Main = 1
End Function
