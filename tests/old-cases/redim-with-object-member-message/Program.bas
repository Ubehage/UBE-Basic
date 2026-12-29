Attribute VB_Name = "Program"
' ReDim of a field of a With's object (With H: ReDim .V(2); VB6, measured 2026-12-21: Method or data member not
' found). Before: compiled.
Option Explicit
Sub Main()
  Dim H As New Holder
  With H
    ReDim .V(2)
  End With
End Sub
