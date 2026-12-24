Attribute VB_Name = "Module1"
Option Explicit

'LastError (T39): the last run-time error that reached the program, number and description; On Error,
'Err.Clear, Err.Number =, Err.Description = and calls that succeed never change it, an error the library
'deals with inside never shows, and Class_Terminate's and a handler's errors do.

Private Z As Long

'Shows Err's number, then LastError's number and description.
Private Sub Show(ByVal What As String)
  Console.WriteLine What & ": " & Err.Number & " " & LastError.Number & " [" & LastError.Description & "]"
End Sub

Private Sub RaiseMine()
  Err.Raise 1000, , "mine"
End Sub

Private Sub RaiseNumber()
  Err.Raise 9
End Sub

'An error the handler gets: LastError has it in the handler already.
Private Sub WithHandler()
  Dim I As Integer
  Dim L As Long
  On Error GoTo Handler
  L = 40000
  I = L
  Exit Sub
Handler:
  Show "in handler"
End Sub

Sub Main()
  On Error Resume Next
  Dim X As Long
  Dim S As String
  Dim B As Boolean
  Dim K As Kid

  Console.Show
  Show "start"
  X = (1 \ Z)
  Show "division"
  Err.Clear
  Show "cleared"
  RaiseMine
  Show "raised"
  Err.Description = "changed"
  Show "description set"
  Err.Clear
  Show "cleared again"
  Err.Number = 5
  Show "number set"
  Err.Clear
  S = Environ("PATH")
  Show "library ok"
  S = Environ("")
  Show "library error"
  Err.Clear
  B = IsNumeric("abc")
  Show "recovered inside " & B
  WithHandler
  Show "after handler"
  Set K = New Kid
  Set K = Nothing
  Show "terminate"
  RaiseNumber
  Show "standard text"
  Console.WriteLine "alone " & LastError
End Sub
