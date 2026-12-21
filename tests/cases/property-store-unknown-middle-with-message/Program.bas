Attribute VB_Name = "Program"
' A name that is no member in a store's path inside With (.Nope.W(1) = 1; VB6: Method or data member not found).
Option Explicit
Sub Main()
  Dim H As New Holder
  With H
    .Nope.W(1) = 1
  End With
End Sub
