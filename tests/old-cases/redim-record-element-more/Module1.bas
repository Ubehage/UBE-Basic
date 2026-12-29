Attribute VB_Name = "Module1"
Option Explicit
Type TA
  Tag As Long
  Arr() As Long
  Names() As String
End Type
Type TB
  Items() As TA
End Type
Private G(1 To 2) As TA

Private Sub Grow(V As Long)
  On Error Resume Next
  ReDim G(1).Arr(1 To 9)
  Console.WriteLine "lock " & CStr(Err.Number) & " " & CStr(UBound(G(1).Arr))
  V = 5
End Sub

Sub Main()
  Dim O(1 To 2) As TB
  Console.Show
  With O(2)
    ReDim .Items(1 To 3)
    ReDim .Items(3).Arr(1 To 2)
    .Items(3).Arr(2) = 4
  End With
  Console.WriteLine "with " & CStr(UBound(O(2).Items(3).Arr)) & " " & CStr(O(2).Items(3).Arr(2))
  ReDim G(1).Arr(1 To 3)
  Grow G(1).Arr(2)
  Console.WriteLine "after " & CStr(G(1).Arr(2)) & " " & CStr(UBound(G(1).Arr))
  ReDim G(2).Names(1 To 2)
  G(2).Names(2) = "hi"
  ReDim Preserve G(2).Names(1 To 3)
  G(2).Names(3) = "yo"
  Console.WriteLine "names " & G(2).Names(2) & G(2).Names(3) & " " & CStr(UBound(G(2).Names))
  Erase G(2).Names
  On Error Resume Next
  Console.WriteLine "erased " & CStr(UBound(G(2).Names))
  Console.WriteLine "err " & CStr(Err.Number)
End Sub
