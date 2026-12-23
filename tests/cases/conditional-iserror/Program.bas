Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If IsError(CVErr(1)) Then
  Console.WriteLine "iserr"
#End If
  Console.WriteLine "end"
End Sub
