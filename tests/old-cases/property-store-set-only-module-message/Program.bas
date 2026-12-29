Attribute VB_Name = "Program"
' A Property Set without a Get of a module in the middle of a path (Set Mod2.PS.K = X; VB6 measured 2026-12-21:
' Invalid use of property). Before 0.0.290 the message said Mod2 had nothing called PS.
Option Explicit
Sub Main()
  Set Mod2.PS.K = New Kid
End Sub
