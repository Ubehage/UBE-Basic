Attribute VB_Name = "Module1"
Option Explicit
Type TA
  Tag As Long
  Arr() As Long
  Pair(1 To 2) As Long
End Type
Type TB
  Items() As TA
  Fixed(1 To 3) As TA
End Type

Sub Main()
  Dim O(1 To 2) As TB
  Dim I As Long
  Console.Show
  ReDim O(2).Items(1 To 3)
  ReDim O(2).Items(3).Arr(1 To 4)
  O(2).Items(3).Arr(4) = 9
  O(2).Items(3).Pair(2) = 5
  O(2).Items(2).Tag = 6
  O(1).Fixed(2).Pair(1) = 7
  ReDim O(1).Fixed(3).Arr(0 To 1)
  O(1).Fixed(3).Arr(1) = 8
  For I = 1 To 4
    O(2).Items(3).Arr(I) = (O(2).Items(3).Arr(I) + I)
  Next I
  Console.WriteLine CStr(O(2).Items(3).Arr(4)) & " " & CStr(O(2).Items(3).Arr(1)) & " " & CStr(O(2).Items(3).Pair(2)) & " " & CStr(O(2).Items(2).Tag)
  Console.WriteLine CStr(O(1).Fixed(2).Pair(1)) & " " & CStr(O(1).Fixed(3).Arr(1)) & " " & CStr(UBound(O(1).Fixed(3).Arr))
  On Error Resume Next
  I = 5
  O(2).Items(3).Arr(I) = 1
  Console.WriteLine CStr(Err.Number)
End Sub
