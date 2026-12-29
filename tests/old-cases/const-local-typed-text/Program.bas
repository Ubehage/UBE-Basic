Attribute VB_Name = "Program"
Option Explicit

'Writes a constant's value and type.
Private Sub W(ByVal Name As String, ByVal V As Variant)
  Console.WriteLine Name & " = " & CStr(V) & " " & TypeName(V)
End Sub

'Local constants of a type, from text and from other kinds.
Sub Main()
  Console.Show
  Const A As Long = "3"
  Const B As Double = "3"
  Const C As Long = "3" + 1
  Const D As Long = "3" * 1
  Const E As Long = 2 + "3"
  Const F = "3"
  Const G = "3" + 1
  Const H As Integer = 3.5@
  Const I As Long = 2.5
  Const J As String = 5
  Const K As Date = "2000-01-02"
  Const L As Boolean = "True"
  Const M As Currency = "1.5"
  Const N As Single = "0.5"
  Const P As Long = A + 1
  Const Q = C * 2
  Const R As Byte = "200"
  Const T As Double = 3
  Dim X As Long
  X = C
  W "A", A: W "B", B: W "C", C: W "D", D: W "E", E: W "F", F: W "G", G: W "H", H: W "I", I
  W "J", J: W "K", K: W "L", L: W "M", M: W "N", N: W "P", P: W "Q", Q: W "R", R: W "T", T: W "X", X
End Sub
