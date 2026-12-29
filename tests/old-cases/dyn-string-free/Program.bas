Function Round(ByVal N As Long) As Long
  Dim S() As String
  Dim I As Long
  ReDim S(1 To 1000)
  For I = 1 To 1000
    S(I) = String$(1000, "x")
  Next I
  Select Case (N Mod 4)
    Case 0
      ReDim S(1 To 10)
    Case 1
      ReDim Preserve S(1 To 10)
    Case 2
      Erase S
  End Select
  Round = 1
End Function

Function Main() As Long
  Dim I As Long
  Dim R As Long
  For I = 1 To 2000
    R = R + Round(I)
  Next I
  Main = R
End Function