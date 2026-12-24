Private Count As Long

Function Fails() As String
  Fails = String$(1000, "f")
  Err.Raise 5
End Function

Function Pick(ByVal S As String) As Long
  On Error Resume Next
  Select Case S & "y"
    Case Fails()
      Pick = 100
    Case String$(1000, "x") & "y" To String$(1000, "x") & "z"
      Exit Function
    Case String$(1000, "w") & "y"
      GoTo Done
    Case Else
      Pick = 2
  End Select
Done:
  Count = Count + 1
End Function

Function Main() As Long
  On Error Resume Next
  Dim S As String
  Dim I As Long
  S = String$(1000, "x")
  For I = 1 To 2000000
    Call Pick(S)
    Call Pick(String$(1000, "w"))
  Next I
  If Count = 2000000 Then Main = 1
End Function
