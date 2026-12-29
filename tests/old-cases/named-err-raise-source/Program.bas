Function Main() As Long
  On Error Resume Next
  Raise1
  If (Err.Number <> 1000) Or (Err.Source <> "here") Then Main = 1
End Function

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise1()
  Err.Raise Source:="here", Number:=1000
End Sub
