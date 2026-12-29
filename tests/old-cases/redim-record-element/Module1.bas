Attribute VB_Name = "Module1"
Option Explicit
Type TA
  Tag As Long
  Arr() As Long
  Names() As String
  Fixed(1 To 2) As Long
End Type
Type TB
  Inner As TA
  Items() As TA
End Type
Private Calls As Long

Private Function NextIndex() As Long
  Calls = (Calls + 1)
  NextIndex = 2
End Function

Private Function Bounds(A() As Long) As String
  On Error Resume Next
  Dim L As Long
  Dim U As Long
  L = LBound(A)
  U = UBound(A)
  If (Err.Number <> 0) Then
    Bounds = "err" & CStr(Err.Number)
  Else
    Bounds = CStr(L) & ".." & CStr(U)
  End If
End Function

Sub Main()
  Dim X(1 To 3) As TA
  Dim O(1 To 2) As TB
  Dim D() As TA
  Dim M(1 To 2, 0 To 1) As TA
  Dim I As Long
  Console.Show
  X(2).Tag = 7
  ReDim X(2).Arr(1 To 5)
  For I = 1 To 5
    X(2).Arr(I) = (I * 10)
  Next I
  Console.WriteLine "a " & Bounds(X(2).Arr) & " " & CStr(X(2).Arr(3)) & " " & CStr(X(2).Tag) & " " & Bounds(X(1).Arr)
  ReDim Preserve X(2).Arr(1 To 7)
  Console.WriteLine "b " & Bounds(X(2).Arr) & " " & CStr(X(2).Arr(5)) & " " & CStr(X(2).Arr(7))
  ReDim X(2).Arr(0 To 1) As Long
  Console.WriteLine "c " & Bounds(X(2).Arr) & " " & CStr(X(2).Arr(0))
  ReDim X(3).Names(1 To 2)
  X(3).Names(2) = "hi"
  Console.WriteLine "d " & CStr(UBound(X(3).Names)) & " " & X(3).Names(2)
  Erase X(2).Arr
  Console.WriteLine "e " & Bounds(X(2).Arr)
  ReDim O(1).Inner.Arr(0 To 2)
  O(1).Inner.Arr(2) = 5
  Console.WriteLine "f " & Bounds(O(1).Inner.Arr) & " " & CStr(O(1).Inner.Arr(2))
  ReDim O(2).Items(1 To 3)
  ReDim O(2).Items(3).Arr(1 To 4)
  O(2).Items(3).Arr(4) = 9
  Console.WriteLine "g " & Bounds(O(2).Items(3).Arr) & " " & CStr(O(2).Items(3).Arr(4))
  ReDim D(1 To 2)
  ReDim D(2).Arr(5 To 6)
  Console.WriteLine "h " & Bounds(D(2).Arr)
  ReDim M(2, 1).Arr(1 To 2)
  Console.WriteLine "i " & Bounds(M(2, 1).Arr) & " " & Bounds(M(1, 1).Arr)
  ReDim X(NextIndex()).Arr(1 To 3)
  Console.WriteLine "j " & CStr(Calls) & " " & Bounds(X(2).Arr)
  On Error Resume Next
  I = 9
  ReDim X(I).Arr(1 To 2)
  Console.WriteLine "k " & CStr(Err.Number)
  Err.Clear
  ReDim X(1).Arr(3 To 1)
  Console.WriteLine "l " & CStr(Err.Number) & " " & Bounds(X(1).Arr)
  Err.Clear
  Dim E() As TA
  ReDim E(1).Arr(1 To 2)
  Console.WriteLine "m " & CStr(Err.Number)
  X(3).Fixed(2) = 6
  X(3).Tag = 4
  Erase X(3).Fixed
  Console.WriteLine "n " & CStr(X(3).Fixed(2)) & " " & CStr(X(3).Tag) & " " & CStr(UBound(X(3).Names))
End Sub
