Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Public FailInit As Boolean
Public Kept As Class1
Public Later As Class1

Private Sub Locals()
  On Error Resume Next
  Dim a As Class1, b As Class1, c As Class1
  Set c = New Class1
  Set a = New Class1
  Set b = New Class1
  Console.WriteLine "locals end"
End Sub

Private Sub Raises()
  Dim a As Class1
  Set a = New Class1
  Err.Raise 6
End Sub

Private Function RaisesToo() As String
  Dim a As Class1
  Set a = New Class1
  RaisesToo = "returned"
  Err.Raise 7
End Function

Sub Main()
  'The errors of Raises, RaisesToo and Class_Initialize come up here; the program goes on and shows Err.
  On Error Resume Next
  Console.Show
  Dim X As Class1
  Dim Y As Class1
  Console.WriteLine "== locals order"
  Locals
  Console.WriteLine "== replace"
  Set X = New Class1
  Set X = New Class1
  Console.WriteLine "replaced"
  Set X = Nothing
  Console.WriteLine "== copy"
  Set X = New Class1
  Set Y = X
  Set X = Nothing
  Console.WriteLine "x cleared"
  Set Y = Y
  Set Y = Nothing
  Console.WriteLine "== left by Err.Raise"
  Raises
  Console.WriteLine "err " & Err.Number
  Err.Clear
  Console.WriteLine "not written: " & RaisesToo()
  Console.WriteLine "err " & Err.Number
  Err.Clear
  Console.WriteLine "== error in Initialize"
  Set X = New Class1
  FailInit = True
  Set X = New Class1
  Console.WriteLine "err " & Err.Number
  Err.Clear
  FailInit = False
  Set X = Nothing
  Console.WriteLine "== module variables"
  Set Later = New Class1
  Set Kept = New Class1
  Set X = New Class1
  Console.WriteLine "end of Main"
End Sub
