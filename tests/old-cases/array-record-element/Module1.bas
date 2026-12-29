Attribute VB_Name = "Module1"
Option Explicit
Type TA
  Tag As Long
  Arr() As Long
End Type

Private Function Cnt(A() As Long) As Long
  Cnt = UBound(A)
  A(1) = 77
End Function

Sub Main()
  Dim X(1 To 3) As TA
  Dim Y() As Long
  Console.Show
  ReDim Y(1 To 4)
  Y(2) = 8
  X(2).Arr = Y
  Console.WriteLine "a " & CStr(UBound(X(2).Arr)) & " " & CStr(X(2).Arr(2))
  Console.WriteLine "b " & CStr(Cnt(X(2).Arr)) & " " & CStr(X(2).Arr(1)) & " " & CStr(Y(1))
  X(1).Arr = X(2).Arr
  Console.WriteLine "c " & CStr(UBound(X(1).Arr)) & " " & CStr(X(1).Arr(1))
  Y = X(1).Arr
  Console.WriteLine "d " & CStr(Y(1))
End Sub
