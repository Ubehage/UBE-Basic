Attribute VB_Name = "Program"
' Set and stores with arguments through another module's variable (Mod2.GH): Set Mod2.GH = X stored nothing before
' 0.0.290 ("GH is no object variable"), and the stores through it were refused. VB6 measured 2026-12-21: the same output.
Option Explicit
Sub Main()
  Console.Show
  On Error Resume Next
  Set Mod2.GH = New Holder
  Console.WriteLine "m1 " & Err.Number & " " & (Mod2.GH Is Nothing): Err.Clear
  Mod2.GH.P2(2) = 3
  Console.WriteLine "m2 " & Err.Number & " " & Mod2.GH.M: Err.Clear
  Set Mod2.GH.K = New Kid
  Mod2.GH.K.W("q") = 4
  Console.WriteLine "m3 " & Err.Number & " " & Mod2.GH.K.M & Mod2.GH.K.LastJ: Err.Clear
  Set Mod2.GH.K.OK(9) = New Kid
  Console.WriteLine "m4 " & Err.Number & " " & Mod2.GH.K.M: Err.Clear
  Set Mod2.GH = Nothing
  Console.WriteLine "m5 " & (Mod2.GH Is Nothing)
End Sub
