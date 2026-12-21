Attribute VB_Name = "Program"
' Erase of the array an object's Variant field holds (Erase H.V; VB6, measured 2026-12-21: compiles and
' changes nothing, H.V keeps its elements). Refused as an obvious error (agent's decision, 2026-12-21).
' Before 0.0.290: "V is not an array; Erase needs the name of an array".
Option Explicit
Sub Main()
  Dim H As New Holder
  H.V = Array(1, 2)
  Erase H.V
End Sub
