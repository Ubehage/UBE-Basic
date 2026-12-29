Attribute VB_Name = "Module1"
Option Explicit

Private Sub Report(ByVal Label As String)
  Console.WriteLine Label & " err " & Err.Number
  Err.Clear
End Sub

Sub Main()
  Console.Show
  Dim O As Object
  Dim P As Object
  Dim V As Variant
  Dim L As Long

  On Error Resume Next
  Set O = New Kid
  O.Name = "k"
  Set O.Value = New Kid
  Report "set on let property"
  O.ReadOnly = 5
  Report "let on get-only"
  L = O.WriteOnly
  Report "get on let-only"
  O.WriteOnly = 3
  Report "let-only"
  O.Name
  Report "field as statement"
  O.Other = 5
  Report "let object field"
  Set O.Thing = O
  Report "set variant field " & TypeName(O.Thing)
  Call O.Run
  Report "call run"
  O.Add
  Report "add none"
  O.Add 1, 2
  Report "add two"
  O.Add 1, 2, 3, 4
  Report "add four"
  O.Twice(2) = 5
  Report "let function"
  Set P = O.Twice(2)
  Report "set from number"
  L = O.Name(1)
  Report "field args"
  Set P = O.GiveVariant
  Report "give variant " & TypeName(P)
  V = O.GiveVariant
  Report "let from variant " & VarType(V)
  O.Many 1, 2, 3
  Report "paramarray"
  L = O.Value(1)
  Report "property extra arg"
  O.Value = "12"
  Report "let text " & O.Value
  O.Value = "x"
  Report "let bad text " & O.Value
  Set O = Nothing
  Console.WriteLine "end"
End Sub
