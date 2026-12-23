Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If Len("abc") = 3 Then
  Console.WriteLine "len works"
#Else
  Console.WriteLine "len not"
#End If
End Sub
