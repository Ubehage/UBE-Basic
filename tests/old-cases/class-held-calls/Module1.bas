Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long

Public Type Pair
  First As Class1
  Second As Class1
End Type

Public Held(1 To 2) As Class1
Public Kept As Pair

Private Function Make(ByVal Name As String) As Class1
  Set Make = New Class1
  Make.Name = Name
End Function

Sub Main()
  Console.Show
  Dim A(1 To 2) As Class1
  Dim R As Pair
  Dim I As Long
  Console.WriteLine "== element"
  Set A(1) = Make("a1")
  A(1).Run
  A(1).Rename "a1x"
  A(1).Rename "a1y", "!"
  Console.WriteLine A(1).Name & " " & A(1).Size
  I = 1
  A(I).Run
  Console.WriteLine "== temporary"
  Make("t").Run
  Make("u").Rename "ux"
  Console.WriteLine "after temps"
  Console.WriteLine "== record member"
  Set R.First = Make("r1")
  R.First.Run
  R.First.Rename "r1x", "?"
  Console.WriteLine R.First.Name & " " & R.First.Size
  Console.WriteLine "== lets go while running"
  Set Held(1) = Make("h1")
  Held(1).DropHeld
  Console.WriteLine "after held"
  Set Kept.First = Make("k1")
  Kept.First.DropPair
  Console.WriteLine "after kept"
  Console.WriteLine "== errors"
  On Error Resume Next
  I = 2
  A(I).Run
  Console.WriteLine "  " & Err.Number
  Err.Clear
  I = 9
  A(I).Run
  Console.WriteLine "  " & Err.Number
  Err.Clear
  R.Second.Run
  Console.WriteLine "  " & Err.Number
  Err.Clear
  On Error GoTo 0
  Console.WriteLine "main end"
End Sub
