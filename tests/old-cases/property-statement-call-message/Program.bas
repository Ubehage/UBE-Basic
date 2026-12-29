Attribute VB_Name = "Program"
' A property of an object called with Call (Call H.K.W("a"); VB6, measured 2026-12-21: Invalid use of property).
' Before: compiled, and the program ran it.
Option Explicit
Sub Main()
  Dim H As New Holder
  Set H.K = New Kid
  Call H.K.W("a")
End Sub
