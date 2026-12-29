' ReDim of an array or Variant in an element of an array of records finds the element after the bounds (0.0.186;
' VB6 measured 2026-12-15, the output is VB6's): a bound that erases H or makes it smaller is error 9 (before, UBE
' wrote into the array H had given back), a larger H gets the array in its new element, each Function is called once.
Option Explicit
Private Type R
  V As Variant
  A() As Long
End Type
Dim H() As R
Dim K As Long
Function Gone() As Long
  Erase H
  Gone = 2
End Function
Function Grow() As Long
  ReDim H(50)
  Grow = 2
End Function
Function Shrink() As Long
  ReDim H(1)
  Shrink = 2
End Function
Function Idx() As Long
  K = K + 1
  Idx = 2
End Function
Sub Main()
  Console.Show
  On Error Resume Next
  ReDim H(3)
  ReDim H(2).A(Gone())
  Console.WriteLine "1 " & Err.Number: Err.Clear
  Console.WriteLine "2 " & UBound(H) & " " & Err.Number: Err.Clear
  ReDim H(3)
  ReDim H(2).A(Shrink())
  Console.WriteLine "3 " & Err.Number & " " & UBound(H): Err.Clear
  ReDim H(3)
  ReDim H(2).V(Gone())
  Console.WriteLine "4 " & Err.Number: Err.Clear
  ReDim H(3)
  ReDim H(2).V(Shrink())
  Console.WriteLine "5 " & Err.Number & " " & UBound(H): Err.Clear
  ReDim H(3)
  ReDim H(2).V(Grow())
  Console.WriteLine "6 " & Err.Number & " " & UBound(H) & " " & UBound(H(2).V): Err.Clear
  ReDim H(3)
  K = 0
  ReDim H(Idx()).A(Idx() + 1)
  Console.WriteLine "7 " & K & " " & UBound(H(2).A) & " " & Err.Number: Err.Clear
  ReDim H(Idx()).A(Shrink())
  Console.WriteLine "8 " & Err.Number & " " & UBound(H): Err.Clear
  ReDim H(3)
  H(2).A = H(2).A
  ReDim Preserve H(2).A(Grow())
  Console.WriteLine "9 " & Err.Number & " " & UBound(H) & " " & UBound(H(2).A): Err.Clear
End Sub
