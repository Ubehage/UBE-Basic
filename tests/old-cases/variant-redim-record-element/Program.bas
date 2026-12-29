' ReDim of the Variant in an element of an array of records (0.0.186; VB6 measured 2026-12-15, the output is
' VB6's): ReDim, Preserve, As <type>, With, an index outside (9). The element is found after the bounds: a bound
' that erases H prints nothing (6, 7: UBound(H) fails too), one that makes H larger puts the array in the new H(2).
Option Explicit
Private Type R
  V As Variant
  A() As Long
End Type
Dim H() As R
Function Gone() As Long
  Erase H
  Gone = 2
End Function
Function Grow() As Long
  ReDim H(50)
  Grow = 2
End Function
Sub Main()
  Dim I As Long
  Console.Show
  On Error Resume Next
  ReDim H(3)
  ReDim H(2).V(3)
  Console.WriteLine "1 " & UBound(H(2).V) & " " & VarType(H(2).V) & " " & Err.Number: Err.Clear
  H(1).V = Array(1, 2)
  ReDim Preserve H(1).V(4)
  Console.WriteLine "2 " & UBound(H(1).V) & " " & H(1).V(1) & " " & Err.Number: Err.Clear
  ReDim H(1).V(2) As String
  Console.WriteLine "3 " & VarType(H(1).V) & " " & Err.Number: Err.Clear
  I = 2
  ReDim H(I + 1).V(I)
  Console.WriteLine "4 " & UBound(H(3).V) & " " & Err.Number: Err.Clear
  ReDim H(9).V(1)
  Console.WriteLine "5 " & Err.Number: Err.Clear
  ReDim H(2).V(Gone())
  Console.WriteLine "6 " & Err.Number & " " & UBound(H): Err.Clear
  ReDim H(3)
  ReDim H(2).A(Gone())
  Console.WriteLine "7 " & Err.Number & " " & UBound(H): Err.Clear
  ReDim H(3)
  ReDim H(2).V(Grow())
  Console.WriteLine "8 " & Err.Number & " " & UBound(H) & " " & UBound(H(2).V): Err.Clear
  ReDim H(3)
  ReDim H(2).A(Grow())
  Console.WriteLine "9 " & Err.Number & " " & UBound(H) & " " & UBound(H(2).A): Err.Clear
  With H(1)
    ReDim .V(5)
    Console.WriteLine "10 " & UBound(.V) & " " & Err.Number: Err.Clear
  End With
End Sub
