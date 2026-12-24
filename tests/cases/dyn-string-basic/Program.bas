Function Main() As Long
  On Error Resume Next
  Dim S() As String
  Dim R As Long
  ReDim S(2)
  R = Len(S(0)) + Len(S(2))
  S(1) = "a"
  S(2) = S(1) & "bc"
  R = (R * 10) + Len(S(2))
  ReDim Preserve S(4)
  R = (R * 10) + Len(S(2)) + Len(S(4))
  If (S(2) <> "abc") Then
    Main = 1
    Exit Function
  End If
  ReDim Preserve S(1)
  ReDim Preserve S(3)
  R = (R * 10) + Len(S(1)) + Len(S(2)) + 4
  ReDim S(3)
  R = (R * 10) + Len(S(1)) + 5
  Erase S
  R = (R * 100) + Len(S(1))
  R = (R * 100) + Err
  Main = R
End Function