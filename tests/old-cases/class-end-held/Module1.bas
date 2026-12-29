Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Private P As Class1
Private Q As Class1

Sub Main()
  Console.Show
  Dim L As Class1
  Set P = New Class1
  Set P.Other = New Class1
  Set Q = New Class1
  Set L = New Class1
  Set L.Other = P
  Console.WriteLine "main end"
End Sub
