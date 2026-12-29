Attribute VB_Name = "Module1"
Option Explicit

Public Type Pair
  First As Kid
  Second As Kid
End Type

Public Type Outer
  Inner As Pair
  Count As Long
End Type

Public R(1 To 2) As Pair

Function MakePair(ByVal Name As String) As Pair
  Set MakePair.First = New Kid
  MakePair.First.Name = Name
End Function

Function Make(ByVal Name As String) As Kid
  Set Make = New Kid
  Make.Name = Name
End Function

Function DropSecond() As String
  Set R(2).First = Nothing
  DropSecond = "late"
End Function

Sub Main()
  Dim O(1 To 2) As Outer
  Dim A(1 To 2) As Kid

  Console.Show
  Set R(1).First = New Kid
  R(1).First.Name = "one"
  R(1).First.Run
  Console.WriteLine CStr(R(1).First.Twice(4))
  Call R(1).First.Run
  Call R(1).First.Twice(5)
  Set R(1).First.Other = New Kid
  R(1).First.Other.Name = "other"
  R(1).First.Other.Run
  Call R(1).First.Other.Run
  Set O(2).Inner.Second = New Kid
  O(2).Inner.Second.Name = "inner"
  O(2).Inner.Second.Run
  Call O(2).Inner.Second.Twice(1)
  MakePair("made").First.Run
  Console.WriteLine CStr(MakePair("made2").First.Twice(3))
  Call MakePair("made3").First.Run
  Set A(1) = New Kid
  A(1).Name = "a1"
  Call A(1).Run
  Call A(1).Twice(6)
  Call Make("m").Run
  Call Make("m2").Twice(7)
  On Error Resume Next
  R(2).First.Run
  Console.WriteLine "nothing " & CStr(Err.Number)
  Err.Clear
  Call R(2).First.Run
  Console.WriteLine "call nothing " & CStr(Err.Number)
  Err.Clear
  Set R(2).First = Make("deep")
  Set R(2).First.Other = Make("deep other")
  R(2).First.Other.Name = DropSecond()
  Console.WriteLine "deep " & CStr(Err.Number)
  On Error GoTo 0
  Console.WriteLine "drop"
  R(1).First.Drop
  Console.WriteLine "end of Main"
End Sub
