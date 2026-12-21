Attribute VB_Name = "Program"
' A property with only a Property Let in the middle of a path (GH.W("a").M = 1; VB6 measured 2026-12-21:
' Invalid use of property). Before 0.0.290 the message said Holder had no member W.
Option Explicit
Sub Main()
  Dim GH As New Holder
  GH.W("a").M = 1
End Sub
