Attribute VB_Name = "Program"
' Erase of a Long field of the object an element gives (Erase A(1).M; VB6, measured 2026-12-21: Expected array).
' 0.0.289 gave this message too; an earlier round of 0.0.290: "Erase cannot empty M through an object: VB6 compiles this ..." (review).
Option Explicit
Sub Main()
  Dim A(1) As Holder
  Set A(1) = New Holder
  Erase A(1).M
End Sub
