Dim Total As Long
Sub Bump()
  GoTo L
  Total = 100
L:
  Total = Total + 2
End Sub
Function V() As Long
  Dim L As Long
  GoTo L
  L = 50
L:
  V = L + 5
End Function
Function Main() As Long
  Bump
  Main = V + Total
End Function
