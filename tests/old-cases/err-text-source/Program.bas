Function Main() As Long
  On Error Resume Next
  Raise1
  If (Err.Source <> "Module1") Or (Err.Description <> "text") Then Main = 1
End Function

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise1()
  Err.Raise 5, "Module1", "text"
End Sub
