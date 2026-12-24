Private Count As Long

Function Fill() As Long
  Dim A(3) As String
  A(0) = String$(1000, "x")
  A(3) = A(0)
  If Len(A(3)) = 1000 Then Count = Count + 1
  Err.Raise 5
  Fill = 1
End Function

Function Main() As Long
  On Error Resume Next
  Dim I As Long
  Dim L As Long
  For I = 1 To 1000000
    L = Fill()
  Next I
  If Count = 1000000 And Err.Number = 5 And L = 0 Then Main = 1
End Function
