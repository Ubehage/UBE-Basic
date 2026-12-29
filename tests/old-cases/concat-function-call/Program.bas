Private Count As Long

Function Next1() As Long
  Count = Count + 1
  Next1 = Count
End Function

Function Main() As Long
  Dim S As String
  S = Next1() & "-" & Next1() & "-" & Next1()
  If S = "1-2-3" Then Main = 1
End Function
