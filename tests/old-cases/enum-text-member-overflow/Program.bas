Attribute VB_Name = "Program"
Option Explicit

'A member whose text is beyond a Long.
Private Enum Kinds
  Alpha = "2"
  Beta = "3000000000"
End Enum

'Never runs.
Sub Main()
  Console.Show
  Console.WriteLine Beta
End Sub
