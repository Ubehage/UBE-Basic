Function Main() As Long
  On Error Resume Next
  Raise1
  If (Err.Description <> "text") Or (Err.HelpFile <> "help.chm") Or (Err.HelpContext <> 10) Then Main = 1
End Function

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise1()
  Err.Raise 5, , "text", "help.chm", 10
End Sub
