Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Dim X As Integer
  Console.Show
  X = 1
  If X = 1 Then Console.WriteLine "then" Else Rem a comment
  If X = 2 Then Console.WriteLine "then 2" Else Rem a comment
  If X = 2 Then
    Console.WriteLine "in"
  Else Rem a comment after a block's Else
    Console.WriteLine "else"
  End If
  Console.WriteLine "end"
End Sub
