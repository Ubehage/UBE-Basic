Attribute VB_Name = "Program"
' A field of an object as the counter of a For (For GH.M = 1 To 2; VB6 measured 2026-12-21: Variable required -
' can't assign to this expression). Before 0.0.290 the message called GH.M a member of a record.
Option Explicit
Sub Main()
  Dim GH As New Holder
  For GH.M = 1 To 2
  Next
End Sub
