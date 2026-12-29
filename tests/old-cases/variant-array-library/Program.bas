Attribute VB_Name = "Program"
Option Explicit

Sub Main()
  Dim A(2) As Long
  Dim V As Variant
  Dim S As String
  Dim B As Boolean
  Dim P() As String

  Console.Show
  On Error Resume Next
  Err.Clear: S = Format(A): Console.WriteLine "format " & Err.Number
  Err.Clear: S = Format(1, A): Console.WriteLine "format style " & Err.Number
  Err.Clear: V = IIf(A, 1, 2): Console.WriteLine "iif cond " & Err.Number & " " & VarType(V)
  V = Empty
  Err.Clear: V = IIf(True, A, 0): Console.WriteLine "iif true " & Err.Number & " " & VarType(V)
  V = Empty
  Err.Clear: V = IIf(False, A, 0): Console.WriteLine "iif false " & Err.Number & " " & VarType(V)
  Err.Clear: S = Environ(A): Console.WriteLine "environ " & Err.Number
  Err.Clear: Randomize A: Console.WriteLine "randomize " & Err.Number
  V = Empty
  Err.Clear: V = CVar(A): Console.WriteLine "cvar " & Err.Number & " " & VarType(V)
  Err.Clear: B = IsDate(A): Console.WriteLine "isdate " & Err.Number & " " & B
  Err.Clear: B = IsMissing(A): Console.WriteLine "ismissing " & Err.Number & " " & B
  Err.Clear: P = Split("a b", A): Console.WriteLine "split " & Err.Number
End Sub
