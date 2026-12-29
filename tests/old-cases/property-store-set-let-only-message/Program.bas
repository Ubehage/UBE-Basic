Attribute VB_Name = "Program"
' Set into a property with only a Property Let, through a path (Set H.K.W(1) = New Kid; VB6: Type mismatch).
Option Explicit
Sub Main()
  Dim H As New Holder
  Set H.K.W(1) = New Kid
End Sub
