Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If Empty = "" Then
  Console.WriteLine "Empty is empty string"
#End If
#If Empty = 0 Then
  Console.WriteLine "Empty is 0"
#End If
#If (Empty & "x") = "x" Then
  Console.WriteLine "Empty cat"
#End If
End Sub
