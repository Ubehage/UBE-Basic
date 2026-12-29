Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If CVErr(1) + 1 = 2 Then
  Console.WriteLine "plus T"
#Else
  Console.WriteLine "plus F"
#End If
  Console.WriteLine "end"
End Sub
