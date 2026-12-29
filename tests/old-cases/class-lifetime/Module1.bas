Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Public FailInit As Boolean
Public Kept As Class1

Private Sub Cycle()
  Dim a As Class1, b As Class1
  Set a = New Class1
  Set b = New Class1
  Set a.Other = b
  Set b.Other = a
  Set a = Nothing
  Console.WriteLine "after a = Nothing"
  Set b = Nothing
  Console.WriteLine "after b = Nothing"
End Sub

Private Sub Locals()
  Dim a As Class1, b As Class1, c As Class1
  Set c = New Class1
  Set a = New Class1
  Set b = New Class1
  Console.WriteLine "locals end"
End Sub

Private Sub ByValClear(ByVal X As Class1)
  Set X = Nothing
End Sub

Private Sub ByRefClear(X As Class1)
  Set X = Nothing
End Sub

Private Function Make() As Class1
  Set Make = New Class1
End Function

Sub Main()
  Console.Show
  Dim X As Class1
  Dim Y As Class1
  Console.WriteLine "== cycle"
  Cycle
  Console.WriteLine "after Cycle returned"
  Console.WriteLine "== locals order"
  Locals
  Console.WriteLine "== replace"
  Set X = New Class1
  Set X = New Class1
  Console.WriteLine "replaced"
  Set X = Nothing
  Console.WriteLine "== temporary"
  Console.WriteLine "twice " & Make().Twice(21)
  Console.WriteLine "after temporary"
  Console.WriteLine "== same object"
  Set X = New Class1
  Set Y = X
  Console.WriteLine "is " & (X Is Y) & " " & (X Is Nothing) & " " & (Nothing Is Nothing) & " " & (X.Self Is X)
  Set X = Nothing
  Console.WriteLine "x cleared, y holds " & Y.Name
  Y.Name = "renamed"
  Set Y = Nothing
  Console.WriteLine "== byval/byref"
  Set X = New Class1
  ByValClear X
  Console.WriteLine "after byval: " & (X Is Nothing)
  ByRefClear X
  Console.WriteLine "after byref: " & (X Is Nothing)
  Console.WriteLine "== error 91"
  On Error Resume Next
  Console.WriteLine "name " & X.Name
  Console.WriteLine "err " & Err.Number
  Err.Clear
  X.Name = "z"
  Console.WriteLine "err " & Err.Number
  Err.Clear
  Console.WriteLine "== error in Initialize"
  FailInit = True
  Set X = New Class1
  Console.WriteLine "err " & Err.Number & " nothing " & (X Is Nothing)
  Err.Clear
  FailInit = False
  Console.WriteLine "== keep"
  Set X = New Class1
  FailInit = True
  Set X = New Class1
  Console.WriteLine "err " & Err.Number & " nothing " & (X Is Nothing) & " name " & X.Name
  Err.Clear
  FailInit = False
  Set X = Nothing
  On Error GoTo 0
  Console.WriteLine "== module variable"
  Set Kept = New Class1
  Set X = New Class1
  Console.WriteLine "end of Main"
End Sub
