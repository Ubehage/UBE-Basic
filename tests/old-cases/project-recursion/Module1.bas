Attribute VB_Name = "Module1"
Option Explicit
Function IsEven(ByVal N As Long) As Boolean
  If N = 0 Then IsEven = True Else IsEven = IsOdd(N - 1)
End Function

Function Main() As Long
  If IsEven(10000) And Not IsEven(777) Then Main = 1
End Function
