'Sources and help files replaced a million times are given back.
Private Sub Fail(ByVal N As Long)
  Err.Raise 1000, "Source " & CStr(N), , "Help " & CStr(N), N
End Sub

Function Main() As Long
  On Error Resume Next
  Dim N As Long
  Dim Total As Long
  For N = 1 To 1000000
    Fail N
    Total = Total + Len(Err.Source) + Len(Err.HelpFile)
    Err.Source = String$(20, "x")
    Err.HelpFile = String$(20, "y")
    Total = Total + Len(Err.Source) + Len(Err.HelpFile)
  Next N
  If (Total <> 63777792) Then Main = 2
End Function
