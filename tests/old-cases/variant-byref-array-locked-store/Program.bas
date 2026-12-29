' A Variant keeps its value while one of its elements is passed ByRef (0.0.182): a number, Empty, Nothing, an
' array, a String, an object, Null, a store through another ByRef parameter and another Variant's value are
' error 10 (also two calls deep), the element is still written through; storing into another element and
' copying the Variant work; the Mid statement is 13. VB6's output, measured 2026-12-15.
Option Explicit
Dim V As Variant
Dim R As Variant
Sub Main()
  Dim H As Long
  Console.Show
  For H = 1 To 12
    ReDim V(3) As Variant
    V(1) = 1
    V(2) = 7
    Touch V(2), H
    Console.WriteLine H & " " & Err.Number & " " & VarType(V) & " " & V(2)
    Err.Clear
  Next H
  ReDim V(3) As Variant
  Outer V(2)
  Console.WriteLine "O " & VarType(V) & " " & V(2)
End Sub
Sub Touch(P As Variant, ByVal How As Long)
  Dim W As Variant
  On Error Resume Next
  Select Case How
    Case 1: V = 5
    Case 2: V = Empty
    Case 3: Set V = Nothing
    Case 4: V = Array(1, 2)
    Case 5: V = "s"
    Case 6: Set V = New Thing
    Case 7: V(1) = 3
    Case 8: Assign V
    Case 9: W = V: W = 1
    Case 10: V = Null
    Case 11: R = V: V = R
    Case 12: Mid(V, 1, 1) = "x"
  End Select
  Console.WriteLine "t" & How & " " & Err.Number & " " & VarType(V) & " " & P
  Err.Clear
  P = 99
End Sub
Sub Assign(Q As Variant)
  Q = 5
End Sub
Sub Outer(P As Variant)
  Inner V(1)
End Sub
Sub Inner(P As Variant)
  On Error Resume Next
  V = 5
  Console.WriteLine "I " & Err.Number & " " & VarType(V)
End Sub
