Attribute VB_Name = "Program"
' A property of Me with only a Property Let in the middle of a path (Me.W("a").M = 1; VB6: Invalid use of
' property, as GH.W("a").M = 1 measured 2026-12-21). Before 0.0.290 the message said Holder had no Public member W.
Option Explicit
Sub Main()
  
End Sub
