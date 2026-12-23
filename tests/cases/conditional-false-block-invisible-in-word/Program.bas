Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If 0 Then
  Console.WriteLine "hidden 1"
#E​nd If
  Console.WriteLine "after end if"
#End If
  Console.WriteLine "end"
End Sub
