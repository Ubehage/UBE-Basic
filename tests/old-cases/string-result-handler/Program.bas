Function Safe() As String
  On Error GoTo Fix
  Safe = "a"
  Err.Raise 5
  Safe = Safe & "c"
  Exit Function
Fix:
  Safe = Safe & "b"
  Resume Next
End Function

Function Main() As Long
  If Safe() = "abc" Then Main = 1
End Function
