Attribute VB_Name = "Program"
' A field of a With's object as the counter of a For (With H: For .M = 1 To 2; VB6, measured 2026-12-21: Variable
' required - can't assign to this expression), as For GH.M. Before: "A member of a With's record ... not supported yet".
Option Explicit
Sub Main()
  Dim H As New Holder
  With H
    For .M = 1 To 2
    Next
  End With
End Sub
