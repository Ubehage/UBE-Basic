Attribute VB_Name = "Program"
' Erase through an object of a Property Get As Long (Erase H.PGL; VB6, measured 2026-12-21: Expected array;
' a Function As Long too). 0.0.289 gave this message too; an earlier round of 0.0.290: "Erase cannot empty PGL through an object: VB6 compiles this ..." (review).
Option Explicit
Sub Main()
  Dim H As New Holder
  Erase H.PGL
End Sub
