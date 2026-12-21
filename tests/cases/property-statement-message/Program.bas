Attribute VB_Name = "Program"
' A property of an object alone as a statement, with its argument and an = after it (H.K.W 1 = 2: W's argument is
' 1 = 2; VB6, measured 2026-12-21: Invalid use of property). Before: compiled.
Option Explicit
Sub Main()
  Dim H As New Holder
  Set H.K = New Kid
  H.K.W 1 = 2
End Sub
