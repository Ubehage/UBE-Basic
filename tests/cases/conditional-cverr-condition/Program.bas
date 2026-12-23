Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If CVErr(1) Then
  Console.WriteLine "cverr true"
#End If
  Console.WriteLine "end"
End Sub
