Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If "1" Then
  Console.WriteLine "str 1 true"
#End If
#If 0.4 Then
  Console.WriteLine "0.4 true"
#End If
#If "abc" Then
  Console.WriteLine "abc"
#End If
End Sub
