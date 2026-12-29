Attribute VB_Name = "Module1"
Option Explicit
Sub Main()
  On Error Resume Next
  Console.Show
  Console.WriteLine Module2.Sum(1, 2, 3) & " " & Sum() & " " & Sum
  Module2.List "a", 1, , "b"
  List "none"
End Sub
