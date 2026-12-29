Attribute VB_Name = "Module1"
' A constant's value may name another module's constant (Module2.X), an Enum's member (E.A) and a module's
' Enum's member (Module2.E.A), as in VB6 (measured 2026-12-15: 5, 9, 9).
Option Explicit
Const C1 As Long = Module2.X
Const C2 As Long = E.A
Const C3 As Long = Module2.E.A
Sub Main()
  Console.Show
  Console.WriteLine CStr(C1) & " " & CStr(C2) & " " & CStr(C3)
End Sub
