Attribute VB_Name = "Program"
' A property with arguments that gives a number, in the middle of a path (GH.P2(1).M = 1; VB6 measured
' 2026-12-21: Invalid qualifier). Before 0.0.290 the message called P2 a field.
Option Explicit
Sub Main()
  Dim GH As New Holder
  GH.P2(1).M = 1
End Sub
