Attribute VB_Name = "Module1"
Option Explicit

Public Type Holder
  Name As String
  Items() As String
End Type

Sub Main()
  On Error Resume Next
  Console.Show
  Dim B As Bag
  Dim C As Bag
  Dim D As Bag
  Set B = New Bag
  B.Fill
  Console.WriteLine "total " & B.Total
  Console.WriteLine "names " & B.Names
  B.Grow
  Console.WriteLine "names " & B.Names
  Console.WriteLine "show " & B.Show
  B.Value = 5
  Console.WriteLine "value " & (B.Value + 1)
  B.Value = "five"
  Console.WriteLine "value " & B.Value & "!"
  B.Value = B.Value & B.Value
  Console.WriteLine "value " & B.Value & " " & VarType(B.Value)
  B.BumpAll
  Console.WriteLine "show " & B.Show
  Console.WriteLine "total " & B.Total
  B.Item(3) = 100
  Console.WriteLine "item " & B.Item(3) & " " & B.Total
  Console.WriteLine "copy " & B.CopyPair
  B.SetThing 42
  Console.WriteLine "thing " & B.Thing & " " & VarType(B.Thing)
  B.SetThing "text"
  Console.WriteLine "thing " & B.Thing
  Set C = New Bag
  C.Value = 3.5
  Console.WriteLine "c " & (C.Value * 2) & " " & C.Total
  Set D = New Bag
  Console.WriteLine "d " & VarType(D.Value) & " " & IsEmpty(D.Value) & " [" & D.Title & "]"
  B.Reset
  Console.WriteLine "names " & B.Names & " " & B.Total
  Console.WriteLine "before end"
  Set B = Nothing
  Console.WriteLine "after end"
  C.Fill
  Set C = Nothing
  Console.WriteLine "done"
End Sub
