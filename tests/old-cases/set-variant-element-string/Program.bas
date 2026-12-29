Attribute VB_Name = "Program"
Option Explicit

'Set of text into an element of the array a Variant holds.
Sub Main()
  Dim V As Variant
  V = Array(1, 2)
  Set V(0) = "x"
End Sub
