Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If K = 1 Then
  Console.WriteLine "K seen before"
#Else
  Console.WriteLine "K not yet"
#End If
End Sub
#Const K = 1
