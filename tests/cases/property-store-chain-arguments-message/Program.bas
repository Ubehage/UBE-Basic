Attribute VB_Name = "Program"
' A store with arguments into a property through an object in the middle of the names (H.K.W("x") = 2) is not
' built yet; 0.0.289 before its review said W has no Property Let. H's own W must not be called instead.
Option Explicit
Sub Main()
  Dim H As New Holder
  Set H.K = New Kid
  H.K.W("x") = 2
End Sub
