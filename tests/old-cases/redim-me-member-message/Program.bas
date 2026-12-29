Attribute VB_Name = "Program"
' ReDim of a field of Me in a class (ReDim Me.V(2); VB6, measured 2026-12-21: Method or data member not found).
' Before 0.0.290: "The name of an array was expected here, after ReDim".
Option Explicit
Sub Main()
  Dim H As New Holder
  H.Grow
End Sub
