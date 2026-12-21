Attribute VB_Name = "Program"
' Erase through an object of a property with only a Property Let (Erase H.PL; VB6, measured 2026-12-21:
' Invalid use of property). 0.0.289: "Holder has no Public member called PL (VB6: Method or data member not found)"; an earlier round of 0.0.290: "Erase cannot empty PL through an object: VB6 compiles this ..." (review).
Option Explicit
Sub Main()
  Dim H As New Holder
  Erase H.PL
End Sub
