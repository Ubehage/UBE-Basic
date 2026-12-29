Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Public Ended As Long
Public Kept As Class1

Private Sub Bump(N As Long)
  N = N + 1
End Sub

Sub Main()
  Console.Show
  Dim X As Class1
  Dim Y As Class1
  Console.WriteLine "== fields"
  Set X = New Class1
  X.Name = "first"
  X.Count = 5
  Console.WriteLine X.Name & " " & X.Count
  X.Count = X.Count * 3 + 1
  Console.WriteLine "count " & X.Count
  Console.WriteLine "== methods"
  X.Add 10
  Console.WriteLine X.Describe()
  Console.WriteLine "twice " & X.Twice(21)
  Console.WriteLine "== object fields"
  X.MakeOther
  Set Y = X.Other
  Console.WriteLine "other " & Y.Name
  Set X.Other = Nothing
  Console.WriteLine "other kept by y: " & Y.Name
  Set Y = Nothing
  Console.WriteLine "== byref field"
  Bump X.Count
  Console.WriteLine "after bump " & X.Count
  Console.WriteLine "== method lets go of its own object"
  Set Kept = New Class1
  Kept.Drop
  Console.WriteLine "after drop"
  Console.WriteLine "== error 91"
  Set X = Nothing
  On Error Resume Next
  Console.WriteLine "name " & X.Name
  Console.WriteLine "err " & Err.Number
  Err.Clear
  X.Count = 1
  Console.WriteLine "err " & Err.Number
  Err.Clear
  X.Add 1
  Console.WriteLine "err " & Err.Number
  Err.Clear
  Set X.Other = New Class1
  Console.WriteLine "err " & Err.Number & " made " & Made
  Err.Clear
  On Error GoTo 0
  Console.WriteLine "end of Main"
End Sub
