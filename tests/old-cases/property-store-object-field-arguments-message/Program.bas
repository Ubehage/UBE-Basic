Attribute VB_Name = "Program"
' A field that holds an object given a value with arguments at the end of a store's path (H.K.KK(1) = 5; VB6, measured
' 2026-12-21: Wrong number of arguments or invalid property assignment, with or without a default member).
Option Explicit
Sub Main()
  Dim H As New Holder
  H.K.KK(1) = 5
End Sub
