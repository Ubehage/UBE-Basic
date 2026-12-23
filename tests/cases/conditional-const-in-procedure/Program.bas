Attribute VB_Name = "Program"
Option Explicit
Sub A()
#Const K = 1
End Sub
Sub Main()
  Console.Show
#If K = 1 Then
  Console.WriteLine "K seen after"
#Else
  Console.WriteLine "K not seen"
#End If
End Sub
