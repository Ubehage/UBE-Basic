Attribute VB_Name = "Module1"
Option Explicit
Type T
  M As PubE
End Type

Sub Main()
  Console.Show
  Dim X As PubE
  Dim Y As Module2.PubE
  Dim V As T
  X = PubB
  Y = Module2.PubE.PubA
  V.M = PubE.PubB
  Console.WriteLine PubA & " " & PubE.PubA & " " & Module2.PubA & " " & Module2.PubE.PubA
  Console.WriteLine X & " " & Y & " " & V.M & " " & Len(V)
End Sub
