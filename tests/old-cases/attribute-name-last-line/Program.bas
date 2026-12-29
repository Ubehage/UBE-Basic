Attribute VB_Name = "Module1"
' A module with two Attribute VB_Name lines is named by the last, as in VB6 (measured 2026-12-15: Alpha.Hello
' is "Variable not defined" there, Beta.Hello runs); UBE used the first until 0.0.195.
Sub Main()
  Console.Show
  Beta.Hello
End Sub
