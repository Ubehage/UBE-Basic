Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Private A(1 To 2) As Class1

Private Function Make(ByVal Name As String) As Class1
  Dim X As Class1
  Set X = New Class1
  X.Name = Name
  Set Make = X
End Function

Private Function Drop() As String
  Console.WriteLine "  dropping"
  Set A(1) = Nothing
  Drop = "dropped"
End Function

Private Function MakeDrop() As Class1
  Console.WriteLine "  dropping"
  Set A(1) = Nothing
  Set MakeDrop = Make("md")
End Function

Sub Main()
  Console.Show
  On Error Resume Next
  Set A(1) = Make("a")
  A(1).Name = Drop()
  Console.WriteLine "  " & Err.Number
  Err.Clear
  Set A(1) = Make("b")
  Set A(1).Other = MakeDrop()
  Console.WriteLine "  " & Err.Number
  Err.Clear
  Console.WriteLine "main end"
End Sub
