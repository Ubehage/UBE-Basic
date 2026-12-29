Private Count As Long

Sub Fill(ByVal N As Long)
  Dim A(1 To 20000) As String
  Dim I As Long
  For I = 1 To 20000 Step 997
    A(I) = String$(N, "h")
  Next I
  A(20000) = A(1) & A(998)
  If Len(A(20000)) = (N * 2) Then Count = Count + 1
End Sub

Function Main() As Long
  Dim I As Long
  For I = 1 To 2000
    Fill 1000
  Next I
  If Count = 2000 Then Main = 1
End Function
