Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#Const E = CVErr(5)
#If E = CVErr(5) Then
  Console.WriteLine "eq T"
#Else
  Console.WriteLine "eq F"
#End If
  Console.WriteLine "end"
End Sub
