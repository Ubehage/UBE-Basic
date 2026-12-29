' Mid on Variant elements in other places (0.0.187; VB6 measured 2026-12-15, the output is VB6's): a Variant in an
' element of a typed array, .V(0) in With, a ParamArray's element (the caller's Variant changes), and a value
' whose Function gives the typed array new bounds (the element is found after it: 9).
Option Explicit
Private Type R
  V As Variant
End Type
Dim A() As Variant
Function Grow() As String
  ReDim A(9)
  A(1) = Array("new")
  Grow = "Q"
End Function
Sub Edit(ParamArray P())
  Mid(P(0)(1), 1, 1) = "Z"
End Sub
Sub Main()
  Dim H(2) As R, W As Variant
  Console.Show
  On Error Resume Next
  ReDim A(2)
  A(1) = Array("abc", "def")
  Mid(A(1)(0), 2, 1) = "Y"
  Console.WriteLine "1 " & A(1)(0) & " " & Err.Number: Err.Clear
  H(2).V = Array("abc")
  With H(2)
    Mid(.V(0), 3, 1) = "W"
    Console.WriteLine "2 " & .V(0) & " " & Err.Number: Err.Clear
  End With
  W = Array("abc", "def")
  Edit W
  Console.WriteLine "3 " & W(1) & " " & Err.Number: Err.Clear
  Mid(A(1)(1), 1, 1) = Grow()
  Console.WriteLine "4 " & UBound(A) & " " & A(1)(0) & " " & Err.Number: Err.Clear
End Sub
