Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If 0 Then
#Else garbage
  Console.WriteLine "after bad else"
#End If
End Sub
