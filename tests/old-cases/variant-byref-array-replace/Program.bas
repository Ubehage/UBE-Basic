' A typed array passed itself to a ByRef Variant parameter and given a new array there (0.0.181): a fixed array
' is error 10 and keeps its elements (owner, 2026-12-15; VB6 empties it); a dynamic one takes only an array of
' its own type (458 for Variants, 13 for Nothing) and Empty is 458. VB6's output, measured 2026-12-15, except
' lines 1 to 3.
Option Explicit

Sub Main()
  Dim A(1 To 3) As Long
  Dim B(1 To 3) As Long
  Dim C(1 To 3) As Long
  Dim D() As Long
  Dim V As Variant

  Console.Show
  On Error Resume Next
  A(1) = 1
  A(2) = 2
  A(3) = 3
  ReplaceBy A, 5
  Console.WriteLine "1 " & Err.Number & " " & LBound(A) & " " & UBound(A) & " " & A(1) & " " & A(2) & " " & A(3)
  Err.Clear
  ReplaceBy B, 3
  Console.WriteLine "2 " & Err.Number & " " & LBound(B) & " " & UBound(B) & " " & B(1) & " " & B(3)
  Err.Clear
  ReplaceBy C, 2
  Console.WriteLine "3 " & Err.Number & " " & LBound(C) & " " & UBound(C) & " " & C(1) & " " & C(2)
  Err.Clear
  ReDim D(1 To 2)
  ReplaceVariants D
  Console.WriteLine "4 " & Err.Number & " " & UBound(D)
  Err.Clear
  ReDim D(1 To 2)
  ReplaceWithVariant D
  Console.WriteLine "5 " & Err.Number & " " & UBound(D) & " " & D(1)
  Err.Clear
  V = A
  ReplaceBy V, 5
  Console.WriteLine "6 " & Err.Number & " " & UBound(V)
  Err.Clear
  ReDim D(1 To 2)
  ReplaceEmpty D
  Console.WriteLine "7 " & Err.Number & " " & UBound(D)
  Err.Clear
  ReDim D(1 To 2)
  SetNothing D
  Console.WriteLine "8 " & Err.Number & " " & UBound(D)
  Err.Clear
End Sub

Sub ReplaceBy(P As Variant, ByVal Count As Long)
  Dim T() As Long
  ReDim T(1 To Count)
  T(1) = 10
  T(Count) = 20
  P = T
End Sub

Sub ReplaceVariants(P As Variant)
  P = Array(1, 2, 3)
End Sub

Sub ReplaceWithVariant(P As Variant)
  Dim W As Variant
  Dim T(1 To 4) As Long
  T(1) = 44
  W = T
  P = W
End Sub

Sub ReplaceEmpty(P As Variant)
  P = Empty
End Sub

Sub SetNothing(P As Variant)
  Set P = Nothing
End Sub
