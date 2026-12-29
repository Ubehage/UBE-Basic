Attribute VB_Name = "Module1"
' CVar of an object gives a Variant that holds it (VarType 9), as VB6 (measured 2026-12-13); storing it without
' Set is error 438 (Nothing: 91), with Set it works. (0.0.138)
Option Explicit

Sub Main()
  Dim K As Kid
  Dim O As Object
  Dim V As Variant
  Console.Show
  On Error Resume Next
  Set K = New Kid
  K.Name = "kid"
  Err.Clear: V = 1: V = CVar(K): Console.WriteLine "V=CVar(K) " & VarType(V) & " " & Err.Number
  Err.Clear: V = 1: Set V = CVar(K): Console.WriteLine "Set V=CVar(K) " & VarType(V) & " " & Err.Number
  Err.Clear: Console.WriteLine "VarType(CVar(K)) " & VarType(CVar(K)) & " " & Err.Number
  Err.Clear: Console.WriteLine "IsObject(CVar(K)) " & IsObject(CVar(K)) & " " & Err.Number
  Err.Clear: V = 1: V = CVar(O): Console.WriteLine "V=CVar(Nothing) " & VarType(V) & " " & Err.Number
  Err.Clear: V = 1: Set V = CVar(O): Console.WriteLine "Set V=CVar(Nothing) " & VarType(V) & " " & Err.Number
  Err.Clear: Set O = Nothing: Set O = CVar(K): Console.WriteLine "Set O=CVar(K) " & (O Is K) & " " & Err.Number
End Sub
