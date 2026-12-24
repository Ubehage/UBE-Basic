Dim E As Long

Sub Fill(S() As String)
  On Error Resume Next
  Dim I As Long
  ReDim S(1 To 3)
  For I = 1 To 3
    S(I) = String$(I, "z")
  Next I
End Sub

Sub Clear(S() As String)
  On Error Resume Next
  Erase S
End Sub

Sub Grow(S() As String)
  On Error Resume Next
  ReDim S(1 To 5)
  E = Err
End Sub

Function Main() As Long
  On Error Resume Next
  Dim D() As String
  Dim T(1 To 3) As String
  Dim R As Long
  Fill D
  R = Len(D(1)) + Len(D(2)) + Len(D(3))
  T(2) = "abc"
  Grow T
  R = (R * 10) + Len(T(2))
  Clear T
  R = (R * 100) + E + Len(T(2))
  Main = R
End Function