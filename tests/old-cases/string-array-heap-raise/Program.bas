Private Count As Long

Function Fill() As Long
  Dim A(1 To 20000) As String
  A(5) = String$(10000, "h")
  A(19999) = A(5)
  If Len(A(19999)) = 10000 Then Count = Count + 1
  Err.Raise 6
End Function

Function Main() As Long
  On Error Resume Next
  Dim I As Long
  Dim L As Long
  For I = 1 To 5000
    L = Fill()
  Next I
  If Count = 5000 And Err.Number = 6 Then Main = 1
End Function
