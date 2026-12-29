Attribute VB_Name = "Program"
' Erase through an object of a Long field (Erase H.M; VB6, measured 2026-12-21: Expected array; an object
' field too). 0.0.289 gave this message too; an earlier round of 0.0.290: "Erase cannot empty M through an object: VB6 compiles this ..." (review).
Option Explicit
Sub Main()
  Dim H As New Holder
  Erase H.M
End Sub
