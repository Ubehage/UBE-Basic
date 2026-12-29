Function Main() As Long
  Dim S As String
  Dim T As String
  If Not ("" = "") Then Exit Function
  If Not (S = "") Then Exit Function
  If Not (S = T) Then Exit Function
  If Not ("a" < "b") Then Exit Function
  If Not ("b" > "abc") Then Exit Function
  If Not ("" < "a") Then Exit Function
  If Not ("ab" < "abc") Then Exit Function
  If "a" < "B" Then Exit Function
  If "A" = "a" Then Exit Function
  If "a" = "a " Then Exit Function
  Main = 1
End Function
