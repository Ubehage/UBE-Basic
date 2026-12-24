Dim S() As String

Function Keep() As String
  On Error Resume Next
  ReDim Preserve S(1 To 1)
  Keep = "X"
End Function

Function Main() As Long
  On Error Resume Next
  Dim R As Long
  ReDim S(1 To 3)
  S(1) = "abc"
  Mid$(S(1), 2) = Keep()
  If (S(1) <> "aXc") Then
    Main = 1
    Exit Function
  End If
  R = Len(S(1))
  ReDim S(1 To 3)
  Mid$(S(3), 1) = Keep()
  R = (R * 10) + Err
  Err.Clear
  ReDim S(1 To 3)
  S(3) = Keep()
  R = (R * 10) + Err
  Err.Clear
  ReDim S(1 To 3)
  S(1) = Keep()
  R = (R * 10) + Err + UBound(S)
  R = (R * 10) + Len(S(1))
  Main = R
End Function