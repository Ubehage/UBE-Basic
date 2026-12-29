Attribute VB_Name = "Module1"
Option Explicit

Sub Main()
  Console.Show
  Dim C As Counter
  Dim A(1 To 3) As Counter
  Dim I As Long
  Dim N As Long
  Set C = New Counter
  Console.WriteLine "== let and exit property"
  C.Value = 5
  C.Value = 500
  Console.WriteLine "  " & C.Value
  Console.WriteLine "== write-only"
  C.Secret = "hidden"
  Console.WriteLine "  " & C.Reveal
  Console.WriteLine "== inside"
  C.Bump
  Console.WriteLine "  " & C.Value
  Console.WriteLine "== byref value"
  N = 4
  C.Twice = N
  Console.WriteLine "  " & N & " " & C.Value
  Console.WriteLine "== other module"
  Limit = 3
  Module2.Limit = Module2.Limit + 4
  Console.WriteLine "  " & Limit
  Set Holder = C
  Holder().Value = 9
  Console.WriteLine "  " & C.Value & " " & (Holder Is C)
  Set Module2.Holder = Nothing
  Console.WriteLine "  " & (Holder Is Nothing)
  Console.WriteLine "== elements"
  For I = 1 To 3
    Set A(I) = New Counter
    Set A(I).NextOne = C
    A(I).Value = I * 10
    A(I).Tag = "t" & I
  Next
  Console.WriteLine "  " & A(1).Value & " " & A(2).Value & " " & A(3).Value & " " & A(3).Tag
  Console.WriteLine "  " & (A(2).NextOne Is C)
  Make(1).Value = 2
  Console.WriteLine "== chain"
  Set C.NextOne = A(1)
  Set A(1).NextOne = A(2)
  Set A(2).NextOne = Nothing
  C.Value = 40
  C.Chain
  Console.WriteLine "  " & A(1).Value & " " & A(2).Value
  Set A(1).NextOne = Nothing
  Set C.NextOne = Nothing
  Console.WriteLine "end"
End Sub
