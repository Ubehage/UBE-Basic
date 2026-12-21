Attribute VB_Name = "Program"
' Names in the middle of stores' paths that are no members (H.Nope.W("x") = 5, K.Zzz.P2(3) = 5, .Nope.W("y") = 6 in a
' With; VB6, measured 2026-12-21: Method or data member not found). Until 0.0.290 they were skipped without a word:
' the program compiled, ran H.W("x") = 5, K.P2(3) = 5 and H.W("y") = 6, and printed "1006 53".
Option Explicit
Sub Main()
  Dim H As New Holder
  Dim K As New Kid
  Console.Show
  Set H.K = New Kid
  H.Nope.W("x") = 5
  K.Zzz.P2(3) = 5
  With H
    .Nope.W("y") = 6
  End With
  Console.WriteLine H.M & " " & K.M
End Sub
