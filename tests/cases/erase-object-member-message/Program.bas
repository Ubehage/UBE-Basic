Attribute VB_Name = "Program"
' Erase of the array a Variant field holds, reached through objects (Erase H.K.VA; VB6, measured 2026-12-21:
' compiles and changes nothing, H.K.VA keeps its elements). Refused as an obvious error (agent's decision, 2026-12-21).
' Before 0.0.290: "H.K is no object, so no name can follow it after a dot (VB6: Invalid qualifier)".
Option Explicit
Sub Main()
  Dim H As New Holder
  Set H.K = New Kid
  H.K.VA = Array(1, 2)
  Erase H.K.VA
End Sub
