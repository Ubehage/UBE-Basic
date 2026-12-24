Private Function Fails(ByVal Which As Long) As Long
  On Error Resume Next
  Dim S As String
  Dim L As LongLong
  S = "kept"
  L = 9223372036854775807
  Select Case Which
    Case 1
      S = String$(1, 65536)
    Case 2
      S = String$(1, -1)
    Case 3
      S = String$(-1, 65)
    Case 4
      S = String$(1, True)
    Case 5
      S = String$(1, L + 1)
      If Err.Number = 6 And S = "kept" Then Fails = 1
      Exit Function
  End Select
  If Err.Number = 5 And S = "kept" Then Fails = 1
End Function

Function Main() As Long
  On Error Resume Next
  If Fails(1) + Fails(2) + Fails(3) + Fails(4) + Fails(5) = 5 Then Main = 1
End Function
