Dim Count As Long
Sub Bump()
  Count = Count + 1
End Sub
Function Main() As Long
  If Count = 0 Then Bump: Bump
  Main = Count
End Function
