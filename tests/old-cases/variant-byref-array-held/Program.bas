' An array a Variant holds, passed ByRef to a Variant parameter (0.0.181): the callee changes, grows and
' replaces the caller's; ByVal and parentheses pass a copy; a typed array passed itself to a Variant parameter;
' elements passed to a Long and to a Variant parameter, and elements holding arrays. VB6's output, measured
' 2026-12-15.
Option Explicit

Sub Main()
  Dim V As Variant
  Dim A(1 To 3) As Long
  Dim D() As Long
  Dim X(1) As Variant
  Dim N As Long

  Console.Show
  On Error Resume Next
  'A Variant holding an array, passed ByRef.
  V = A
  ChangeIt V
  Console.WriteLine "1 " & V(2) & " " & UBound(V)
  V = A
  ChangeVal V
  Console.WriteLine "2 " & V(2)
  V = A
  ChangeIt (V)
  Console.WriteLine "3 " & V(2)
  V = A
  GrowIt V
  Console.WriteLine "4 " & UBound(V) & " " & Err.Number
  Err.Clear
  V = A
  Replace V
  Console.WriteLine "5 " & VarType(V)
  'A typed array passed to a ByRef Variant parameter.
  ChangeIt A
  Console.WriteLine "6 " & A(2) & " " & Err.Number
  Err.Clear
  ReDim D(1 To 2)
  GrowIt D
  Console.WriteLine "7 " & UBound(D) & " " & Err.Number
  Err.Clear
  ReDim D(1 To 2)
  Replace D
  Console.WriteLine "8 " & UBound(D) & " " & Err.Number
  Err.Clear
  Look A, A
  'An element passed ByRef.
  V = A
  N = 0
  BumpLong (V(2))
  Console.WriteLine "9 " & V(2) & " " & Err.Number
  Err.Clear
  BumpVariant V(2)
  Console.WriteLine "10 " & V(2) & " " & Err.Number
  Err.Clear
  V = X
  V(0) = 1
  BumpVariant V(0)
  Console.WriteLine "11 " & V(0) & " " & Err.Number
  Err.Clear
  'An element holding an array, passed ByRef.
  V(1) = A
  ChangeIt V(1)
  Console.WriteLine "12 " & V(1)(2) & " " & Err.Number
  Err.Clear
  'Variant array elements holding arrays.
  X(0) = A
  ChangeIt X(0)
  Console.WriteLine "13 " & X(0)(2)
  X(0)(3) = 33
  Console.WriteLine "14 " & X(0)(3) & " " & Err.Number
  Err.Clear
End Sub

Sub ChangeIt(P As Variant)
  P(2) = 42
End Sub

Sub ChangeVal(ByVal P As Variant)
  P(2) = 42
End Sub

Sub GrowIt(P As Variant)
  ReDim Preserve P(1 To 6)
End Sub

Sub Replace(P As Variant)
  P = "done"
End Sub

Sub Look(P As Variant, Q As Variant)
  P(1) = 11
  Console.WriteLine "L " & Q(1)
End Sub

Sub BumpLong(P As Long)
  P = P + 1
End Sub

Sub BumpVariant(P As Variant)
  P = P + 1
End Sub
