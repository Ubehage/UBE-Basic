Attribute VB_Name = "Module2"
Option Explicit
Function IsOdd(ByVal N As Long) As Boolean
  If N = 0 Then IsOdd = False Else IsOdd = IsEven(N - 1)
End Function
