Attribute VB_Name = "Program"
' Erase Me.mArr of a Private array in a class (VB6, measured 2026-12-21: Method or data member not found; Erase
' mArr without Me works). 0.0.289: "The name of an array was expected here, after Erase."; an earlier round of 0.0.290: "Erase cannot empty mArr through an object: VB6 compiles this ..." (review).
Option Explicit
Sub Main()
  Dim H As New Holder
  H.Work
End Sub
