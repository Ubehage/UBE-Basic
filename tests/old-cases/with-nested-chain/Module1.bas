Attribute VB_Name = "Module1"
Option Explicit

Private Type Cell
  X As Long
End Type

Private Type Row
  Cells(1 To 5) As Cell
End Type

Private Type Table
  Inner As Row
End Type

Sub Main()
  Console.Show
  Dim MyObject As Outer
  Dim R As Table
  Set MyObject = New Outer
  With MyObject
    With .Part
      With .Index(3)
        .X = 5
      End With
    End With
  End With
  Console.WriteLine "object " & MyObject.Part.Index(3).X & " " & MyObject.Part.Index(2).X
  With R
    With .Inner
      With .Cells(3)
        .X = 5
      End With
    End With
  End With
  Console.WriteLine "record " & R.Inner.Cells(3).X & " " & R.Inner.Cells(2).X
End Sub
