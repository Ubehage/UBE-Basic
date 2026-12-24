Private Sub Fail(ByVal N As Long)
  Err.Raise 1000 + (N Mod 7), , "Error number " & CStr(N)
End Sub

Function Main() As Long
  On Error Resume Next
  Dim N As Long
  Dim Total As Long
  For N = 1 To 1000000
    Fail N
    Total = Total + Len(Err.Description)
    Err.Description = String$(20, "x")
    Total = Total + Len(Err.Description)
  Next N
  If (Total = 38888896) Then Main = 1
End Function
