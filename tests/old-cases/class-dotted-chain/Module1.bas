Attribute VB_Name = "Module1"
Option Explicit

Private Type Pair
  First As Node
  Count As Long
End Type

Private X As Node

Private Function Make(ByVal Name As String) As Node
  Set Make = New Node
  Make.Name = Name
End Function

Private Function Fresh() As Node
  Set Fresh = Make("fresh")
End Function

Private Function Cut() As Long
  Console.WriteLine "  cut"
  Set X.NextOne = Nothing
  Cut = 3
End Function

Private Function CutText() As String
  Console.WriteLine "  cut"
  Set X.NextOne = Nothing
  CutText = "late"
End Function

Sub Main()
  Console.Show
  Dim P As Pair
  Dim A(1 To 2) As Node
  Set X = Make("a")
  Set X.NextOne = Make("b")
  Set X.NextOne.NextOne = Make("c")
  Console.WriteLine "== read"
  Console.WriteLine "  " & X.NextOne.Name & " " & X.NextOne.NextOne.Name & " " & X.Kid.Name & " " & X.Kid.Kid.Name
  Console.WriteLine "== store"
  X.NextOne.Name = "B"
  X.Kid.NextOne.Name = "C"
  X.NextOne.Value = 7
  X.Kid.Kid.Value = 8
  Console.WriteLine "  " & X.NextOne.Name & " " & X.NextOne.NextOne.Name & " " & X.NextOne.Value & " " & X.NextOne.NextOne.Value
  Console.WriteLine "== calls"
  X.NextOne.Show
  X.Kid.Kid.Show
  Console.WriteLine "  " & X.NextOne.Twice(5) & " " & X.Kid.Twice(6)
  Console.WriteLine "== function without parentheses"
  Set Root = X
  Console.WriteLine "  " & Top.Name & " " & Top.NextOne.Name & " " & Module2.Top.Kid.Name
  Top.Name = "A"
  Top.Show
  Console.WriteLine "  " & Make("m").Name
  Make("n").Show
  Console.WriteLine "  " & (Make("o").Kid Is Nothing)
  Set Root = Nothing
  Console.WriteLine "== record and element"
  Set P.First = X
  Set A(1) = X
  Console.WriteLine "  " & P.First.NextOne.Name & " " & A(1).NextOne.Name & " " & A(1).Kid.NextOne.Name
  P.First.NextOne.Value = 9
  A(1).NextOne.Name = "B2"
  Console.WriteLine "  " & X.NextOne.Value & " " & X.NextOne.Name
  Set P.First = Nothing
  Set A(1) = Nothing
  Console.WriteLine "== inside"
  X.Inside
  Console.WriteLine "  " & X.NextOne.Name & " " & X.NextOne.Value
  Console.WriteLine "== kept while the arguments run"
  Console.WriteLine "  " & X.NextOne.Twice(Cut())
  Console.WriteLine "  after"
  Set X.NextOne = Make("d")
  X.NextOne.Name = CutText()
  Console.WriteLine "  after"
  Set X.NextOne = Make("e")
  X.Kid.Value = Cut()
  Console.WriteLine "  after"
  Console.WriteLine "== stores into a call's object"
  Set Root = X
  Fresh.Name = "f"
  Console.WriteLine "  " & Fresh.Name
  Top().Name = "A2"
  Set Top().NextOne = Make("g")
  Set Top.NextOne.NextOne = Make("g2")
  Console.WriteLine "  " & X.Name & " " & X.NextOne.Name & " " & Top.NextOne.NextOne.Name
  Set Root = Nothing
  Console.WriteLine "== deeper kept"
  X.NextOne.NextOne.Value = Cut()
  Console.WriteLine "  after"
  Console.WriteLine "== nothing"
  On Error Resume Next
  Console.WriteLine "  " & X.NextOne.Name
  Console.WriteLine "  read " & Err.Number
  Err.Clear
  X.NextOne.Name = "z"
  Console.WriteLine "  store " & Err.Number
  Err.Clear
  X.Kid.Show
  Console.WriteLine "  call " & Err.Number
  On Error GoTo 0
  Console.WriteLine "end"
End Sub
