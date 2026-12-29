Dim Count As Long
Sub Bump()
  Count = Count + 1
End Sub
Function Shadow() As Long
  Dim Count As Long
  Count = 100
  Shadow = Count
End Function
Function Main() As Long
  Bump
  Bump
  Main = Shadow + Count
End Function
