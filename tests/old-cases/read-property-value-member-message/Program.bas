Attribute VB_Name = "Program"
' A name after a property that gives a number, read (X = H.K.W("a").Nope; VB6, measured 2026-12-21: Invalid
' qualifier), as the store gives it. Before: "W gives a Long, not a record; it has no members."
Option Explicit
Sub Main()
  Dim H As New Holder
  Dim X As Long
  X = H.K.W("a").Nope
End Sub
