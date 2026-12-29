'A project without Name=: Err.Source is the project file's name without its extension.
Function Main() As Long
  On Error Resume Next
  Raise1
  If (Err.Source <> "Tool") Then Main = 1
End Function

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise1()
  Err.Raise 5
End Sub
