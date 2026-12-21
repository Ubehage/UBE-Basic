Attribute VB_Name = "Program"
' Erase through an object of a Sub (Erase H.DoIt; VB6, measured 2026-12-21: Expected Function or variable).
' 0.0.289: "DoIt is not an array; Erase needs the name of an array (VB6: Expected array)"; an earlier round of 0.0.290: "Erase cannot empty DoIt through an object: VB6 compiles this ..." (review).
Option Explicit
Sub Main()
  Dim H As New Holder
  Erase H.DoIt
End Sub
