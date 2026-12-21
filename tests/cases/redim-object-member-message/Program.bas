Attribute VB_Name = "Program"
' ReDim of a Variant field reached through objects (ReDim H.K.VA(2); VB6, measured 2026-12-21: Method or data member
' not found). Before 0.0.290: "H.K is no object, so no name can follow it after a dot (VB6: Invalid qualifier)".
Option Explicit
Sub Main()
  Dim H As New Holder
  Set H.K = New Kid
  ReDim H.K.VA(2)
End Sub
