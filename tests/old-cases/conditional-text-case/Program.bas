Attribute VB_Name = "Program"
Option Explicit
#Const S = "A"
Sub Main()
  Console.Show
#If S = "a" Then
  Console.WriteLine "S=a"
#End If
#If S <> "a" Then
  Console.WriteLine "S<>a"
#End If
#If "Ä" = "ä" Then
  Console.WriteLine "umlaut fold"
#End If
End Sub
