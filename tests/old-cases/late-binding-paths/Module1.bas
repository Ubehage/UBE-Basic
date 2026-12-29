Attribute VB_Name = "Module1"
Option Explicit

Private Type Holder
  V As Variant
  O As Object
End Type

Public Kept As Variant

Private Sub Report(ByVal Label As String)
  Console.WriteLine Label & " err " & Err.Number
  Err.Clear
End Sub

Private Function MakeV(ByVal Name As String) As Variant
  Dim K As Kid
  Set K = New Kid
  K.Name = Name
  Set MakeV = K
End Function

Sub Main()
  Console.Show
  Dim R As Holder
  Dim A(1 To 2) As Variant
  Dim B(1 To 2) As Object
  Dim L As Long
  Dim S As String

  On Error Resume Next
  Set R.V = New Kid
  R.V.Name = "rv"
  Console.WriteLine "record variant " & R.V.Name & " " & R.V.Twice(2)
  Set R.O = R.V
  Console.WriteLine "record object " & R.O.Name & " " & R.O.Twice(3)
  R.O.Name = "ro"
  Console.WriteLine "record object name " & R.V.Name
  R.O.Add 4
  Console.WriteLine "record object count " & R.V.Count
  Set Kept = New Kid
  Module1.Kept.Name = "kept"
  Console.WriteLine "module " & Module1.Kept.Name & " " & Kept.Name
  Set A(1) = MakeV("a1")
  Console.WriteLine "variant element " & A(1).Name & " " & A(1).Twice(4)
  A(1).Name = "a1b"
  Console.WriteLine "variant element name " & A(1).Name
  S = A(2).Name
  Report "empty element"
  Set B(2) = MakeV("b2")
  Console.WriteLine "object element " & B(2).Name
  B(2).Count = 3
  Console.WriteLine "object element count " & B(2).Count
  S = B(1).Name
  Report "nothing element"
  Console.WriteLine "function " & MakeV("f").Name & " " & MakeV("g").Twice(5)
  Set B(2).Thing = A(1)
  Console.WriteLine "chain " & B(2).Thing.Name & " " & B(2).Thing.Twice(6)
  B(2).Thing.Name = "chained"
  Console.WriteLine "chain name " & A(1).Name
  For L = 1 To 1000000
    B(2).Add 1
  Next L
  Console.WriteLine "many " & B(2).Count
  Set B(2) = Nothing
  A(1) = Empty
  Set R.O = Nothing
  Set R.V = Nothing
  Console.WriteLine "end of main"
End Sub
