Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If CVErr(1) = 1 Then
  Console.WriteLine "num T"
#Else
  Console.WriteLine "num F"
#End If
  Console.WriteLine "end"
End Sub
