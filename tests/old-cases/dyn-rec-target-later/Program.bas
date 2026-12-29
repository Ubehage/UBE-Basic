Type TR
  L As Long
  S As String
  V(1 To 2) As Long
End Type

Dim A() As TR

Function Grow() As Long
  ReDim Preserve A(1 To 5)
  Grow = 7
End Function

Function Shrink() As Long
  ReDim Preserve A(1 To 1)
  Shrink = 8
End Function

Function Rec2() As TR
  ReDim Preserve A(1 To 1)
  Rec2.L = 5
End Function

Function KeepX() As String
  ReDim Preserve A(1 To 1)
  KeepX = "X"
End Function

Function Main() As Long
  Dim R As Long
  On Error Resume Next
  ReDim A(1 To 3)
  A(1).L = Grow()
  R = A(1).L + UBound(A)
  ReDim A(1 To 3)
  A(1).V(2) = Grow()
  R = (R * 100) + A(1).V(2) + UBound(A)
  ReDim A(1 To 3)
  A(1).S = "s" & Grow()
  R = (R * 100) + Len(A(1).S) + UBound(A)
  ReDim A(1 To 3)
  Err.Clear
  A(3).L = Shrink()
  R = (R * 10) + Err.Number
  ReDim A(1 To 3)
  Err.Clear
  A(2) = Rec2()
  R = (R * 10) + Err.Number
  ReDim A(1 To 3)
  A(1).S = "abc"
  Mid$(A(1).S, 2) = KeepX()
  If (A(1).S = "aXc") Then
    R = (R * 10) + 1
  Else
    R = R * 10
  End If
  Main = R
End Function
