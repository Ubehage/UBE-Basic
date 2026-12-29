Private Count As Long

Sub Fill()
  Dim A(3) As String
  Dim I As Long
  On Error GoTo Failed
  A(0) = String$(1000, "x")
  A(1) = A(0)
  I = 4
  A(I) = A(1)
  Exit Sub
Failed:
  If Err.Number = 9 Then Count = Count + 1
  A(2) = A(0) & A(1)
End Sub

Function Main() As Long
  Dim I As Long
  For I = 1 To 1000000
    Fill
  Next I
  If Count = 1000000 Then Main = 1
End Function
