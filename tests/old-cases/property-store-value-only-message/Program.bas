Attribute VB_Name = "Program"
' A store with arguments into a property whose Let takes only the value, through an element (A(1).Q2(1) = 5; VB6:
' Invalid use of property). Before 0.0.290: "not built yet".
Option Explicit
Sub Main()
  Dim A(2) As New Holder
  A(1).Q2(1) = 5
End Sub
