Attribute VB_Name = "Program"
' A store with a named argument into a property of an element's object (A(1).W(J:="x") = 2) is not built yet; 0.0.289
' before its review said only Subs, Functions, Declares and VB6's functions take named arguments.
Option Explicit
Sub Main()
  Dim A(1 To 2) As New Kid
  A(1).W(J:="x") = 2
End Sub
