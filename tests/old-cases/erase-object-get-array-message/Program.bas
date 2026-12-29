Attribute VB_Name = "Program"
' Erase through an object of a Property Get As Long() (Erase H.PGA; VB6, measured 2026-12-21: compiles, reads
' PGA and empties only that copy; the class's array keeps UBound 4). Refused as an obvious error (agent's decision,
' 2026-12-21). 0.0.289: "PGA is not an array; Erase needs the name of an array (VB6: Expected array)"; an earlier round of 0.0.290 refused it saying "empties only a copy of PGA", with the advice PGA = Empty (review).
Option Explicit
Sub Main()
  Dim H As New Holder
  H.Work
  Erase H.PGA
End Sub
