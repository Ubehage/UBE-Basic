Dim Count As Long
Sub Bump()
  Count = Count + 1
End Sub
Function Main() As Long
  Call Bump: Bump
  Main = Count
End Function
