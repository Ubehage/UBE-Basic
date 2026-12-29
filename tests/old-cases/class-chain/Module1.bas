Attribute VB_Name = "Module1"
Option Explicit

Public Ended As Long
Public Expected As Long
Public Wrong As Long

Private Sub Chain(ByVal Count As Long)
  Dim Head As Class1
  Dim Item As Class1
  Dim I As Long
  For I = 1 To Count
    Set Item = New Class1
    Item.Number = I
    Set Item.Other = Head
    Set Head = Item
  Next I
  Set Item = Nothing
  Ended = 0
  Expected = Count
  Wrong = 0
  Set Head = Nothing
  Console.WriteLine Count & " in a chain: " & Ended & " ended, " & Wrong & " out of order"
End Sub

Sub Main()
  Console.Show
  Chain 10
  Chain 100000
  Chain 1000000
  Chain 3000000
End Sub
