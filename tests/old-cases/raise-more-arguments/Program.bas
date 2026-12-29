Function Main() As Long
  On Error Resume Next
  Raise1
  If (Err.Number <> 5) Or (Err.Source <> "6") Then Main = 1
End Function

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise1()
  Err.Raise 5, 6
End Sub
