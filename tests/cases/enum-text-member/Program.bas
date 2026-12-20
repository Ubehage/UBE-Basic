Attribute VB_Name = "Program"
Option Explicit

'Members whose value is text: read as a Long when compiling, the next member one more.
Private Enum Kinds
  Alpha = "3"
  Beta
  Gamma = "2.5"
  Delta = " &H10 "
  Epsilon = "-1"
  Zeta
End Enum

'Writes the members and their type.
Sub Main()
  Console.Show
  Console.WriteLine Alpha & " " & Beta & " " & Gamma & " " & Delta & " " & Epsilon & " " & Zeta & " " & TypeName(Alpha)
End Sub
