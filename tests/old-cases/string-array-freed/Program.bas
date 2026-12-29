Private Count As Long

Sub Fill()
  Dim A(1 To 4) As String
  Dim B(1, 1) As String
  A(1) = String$(1000, "x")
  A(3) = A(1)
  A(4) = A(3) & A(1)
  B(1, 1) = A(4)
  A(3) = ""
  If Len(B(1, 1)) = 2000 Then Count = Count + 1
End Sub

Function Main() As Long
  Dim I As Long
  For I = 1 To 1000000
    Fill
  Next I
  If Count = 1000000 Then Main = 1
End Function
