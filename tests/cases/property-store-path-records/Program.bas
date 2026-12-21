Attribute VB_Name = "Program"
' Stores through properties and fields of objects reached through records: an element of a record's array of
' records, a ByRef record, With, Program.GT(1), Mod2.GT(1), and the record a Function gives (with and without
' parentheses, after a module's name). Before 0.0.290 these were refused ("cannot be called yet", "H.K is no object").
' VB6 measured 2026-12-21: the same output.
Option Explicit
Type TI
  KA(2) As Kid
  K As Kid
End Type
Type TOut
  I(1) As TI
  H As Holder
End Type
Public GT(1) As TOut
Function MakeR() As TOut
  Set MakeR.H = New Holder
  Set MakeR.H.K = New Kid
  Set MakeR.I(1).K = New Kid
  MakeR.I(1).K.M = 50
End Function
Sub Through(R As TOut)
  R.I(0).K.P2(2) = 5
End Sub
Sub Main()
  Dim S As TOut
  Dim T(1) As TOut
  Console.Show
  On Error Resume Next
  Set S.I(1).K = New Kid
  S.I(1).K.P2(1) = 7
  Console.WriteLine "e1 " & Err.Number & " " & S.I(1).K.M: Err.Clear
  S.I(1).K.W(J:="a") = 4
  Console.WriteLine "e2 " & Err.Number & " " & S.I(1).K.M & S.I(1).K.LastJ: Err.Clear
  Set S.I(1).K.OK(3) = New Kid
  Console.WriteLine "e3 " & Err.Number & " " & S.I(1).K.M & " " & (S.I(1).K.KK Is Nothing): Err.Clear
  Set T(1).I(1).K = New Kid
  T(1).I(1).K.P2(2) = 4
  Console.WriteLine "e4 " & Err.Number & " " & T(1).I(1).K.M: Err.Clear
  Set S.I(0).K = New Kid
  Through S
  Console.WriteLine "e5 " & Err.Number & " " & S.I(0).K.M: Err.Clear
  Set GT(1).I(1).K = New Kid
  Set GT(1).H = New Holder
  Set GT(1).H.K = New Kid
  With GT(1)
    .I(1).K.P2(1) = 2
    .H.K.W("w") = 3
  End With
  Console.WriteLine "e6 " & Err.Number & " " & GT(1).I(1).K.M & " " & GT(1).H.K.M & GT(1).H.K.LastJ: Err.Clear
  Program.GT(1).H.K.M = 8
  Console.WriteLine "e7 " & Err.Number & " " & GT(1).H.K.M: Err.Clear
  Set Program.GT(1).H.K.KK = New Kid
  Console.WriteLine "e8 " & Err.Number & " " & (GT(1).H.K.KK Is Nothing): Err.Clear
  Program.GT(1).H.P2(3) = 2
  Console.WriteLine "e9 " & Err.Number & " " & GT(1).H.M: Err.Clear
  Program.GT(1).I(1).K.P2(4) = 1
  Console.WriteLine "e10 " & Err.Number & " " & GT(1).I(1).K.M: Err.Clear
  Set Mod2.GT(1).H = New Holder
  Mod2.GT(1).H.P2(1) = 6
  Console.WriteLine "e11 " & Err.Number & " " & Mod2.GT(1).H.M: Err.Clear
  Set Mod2.GT(1).H.K = New Kid
  Mod2.GT(1).H.K.M = 9
  Console.WriteLine "e12 " & Err.Number & " " & Mod2.GT(1).H.K.M: Err.Clear
  MakeR().I(1).K.P2(1) = 7
  Console.WriteLine "e13 " & Err.Number & " " & MakeR().I(1).K.M: Err.Clear
  MakeR.I(1).K.P2(1) = 7
  Console.WriteLine "e14 " & Err.Number: Err.Clear
  Program.MakeR.H.K.W("a") = 1
  Console.WriteLine "e15 " & Err.Number: Err.Clear
  Mod2.MakeR2.H.K.W("b") = 2
  Console.WriteLine "e16 " & Err.Number & " " & Mod2.MakeR2.H.K.W("c"): Err.Clear
End Sub
