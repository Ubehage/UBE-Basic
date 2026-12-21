Attribute VB_Name = "Program"
' A name in the middle of a store's path that is no member (H.Nope.W("x") = 5; VB6: Method or data member not found).
' Before 0.0.290 it was skipped and H.W("x") = 5 ran.
Option Explicit
Sub Main()
  Dim H As New Holder
  H.Nope.W("x") = 5
End Sub
