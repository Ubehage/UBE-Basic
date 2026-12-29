Attribute VB_Name = "Program"
Option Explicit
#Const A = 1 'comment
#Const B = A _
  + 1
Sub Main()
  Console.Show
#If B = 2 Then
  Console.WriteLine "B 2"
#End If
End Sub
