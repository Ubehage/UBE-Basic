Attribute VB_Name = "Module1"
' A module with two Attribute VB_Name lines is named by the last, as in VB6 (measured 2026-12-15: Alpha.Hello
' is "Variable not defined" there, Beta.Hello runs): the first name is not the module's.
Sub Main()
  Console.Show
  Alpha.Hello
End Sub
