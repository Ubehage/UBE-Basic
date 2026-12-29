Attribute VB_Name = "Program"
' Set with arguments into a field that holds an object of a class without a default member (Set H.K(1) = New Kid;
' VB6, measured 2026-12-21: error 438 when it runs, 91 when H.K is Nothing). Before 0.0.290: "K is a field of
' H's object; it cannot be called".
Option Explicit
Sub Main()
  Dim H As New Holder
  Set H.K = New Kid
  Set H.K(1) = New Kid
End Sub
