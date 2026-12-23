Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If CVErr(1) & "" = "Error 1" Then
  Console.WriteLine "text T"
#Else
  Console.WriteLine "text F"
#End If
  Console.WriteLine "end"
End Sub
