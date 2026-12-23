Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If 0 Then
#Const X = 1
#End If
#If X = 1 Then
  Console.WriteLine "X set in false block"
#Else
  Console.WriteLine "X not set"
#End If
End Sub
