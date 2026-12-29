Attribute VB_Name = "Program"
' Erase through an object of a name its class does not have (Erase H.Nope; VB6, measured 2026-12-21:
' Method or data member not found). 0.0.289 gave this message too; an earlier round of 0.0.290: "Erase cannot empty Nope through an object: VB6 compiles this ..." (review).
Option Explicit
Sub Main()
  Dim H As New Holder
  Erase H.Nope
End Sub
