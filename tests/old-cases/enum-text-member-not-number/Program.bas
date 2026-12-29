Attribute VB_Name = "Program"
Option Explicit

'A member whose text is no number.
Private Enum Kinds
  Alpha = "x"
End Enum

'Never runs.
Sub Main()
  Console.Show
  Console.WriteLine Alpha
End Sub
