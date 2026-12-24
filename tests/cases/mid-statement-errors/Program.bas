Private Function Fails(ByVal Which As Long) As Long
  On Error Resume Next
  Dim S As String
  Dim T As String
  S = "abcdef"
  Select Case Which
    Case 1
      Mid$(S, 7) = "X"
    Case 2
      Mid$(S, 0) = "X"
    Case 3
      Mid$(S, 2, -1) = "XYZ"
    Case 4
      Mid$(T, 1) = "X"
      S = S & T
  End Select
  If Err.Number = 5 And S = "abcdef" Then Fails = 1
End Function

Function Main() As Long
  On Error Resume Next
  If Fails(1) + Fails(2) + Fails(3) + Fails(4) = 4 Then Main = 1
End Function
