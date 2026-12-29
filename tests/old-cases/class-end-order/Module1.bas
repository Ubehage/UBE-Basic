Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Private V1 As Class1
Private F1(1 To 2) As Class1
Private V2 As Class1
Private H1() As Class1
Private V3 As Class1
Private F2(0 To 0) As Class1

Private Function Make(ByVal Name As String) As Class1
  Dim X As Class1
  Set X = New Class1
  X.Name = Name
  Set Make = X
End Function

Sub Main()
  Console.Show
  Set V3 = Make("v3")
  Set F2(0) = Make("f2")
  ReDim H1(0 To 1)
  Set H1(1) = Make("h1b")
  Set H1(0) = Make("h1a")
  Set V2 = Make("v2")
  Set F1(2) = Make("f1b")
  Set F1(1) = Make("f1a")
  Set V1 = Make("v1")
  Module2.Fill
  Console.WriteLine "main end"
End Sub
