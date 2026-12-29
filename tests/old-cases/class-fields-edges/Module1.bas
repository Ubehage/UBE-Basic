Attribute VB_Name = "Module1"
Option Explicit

Private Sub Change(V As Variant)
  V = "changed"
End Sub

Private Function Make(ByVal V As Variant) As Box
  Dim X As Box
  Set X = New Box
  X.Value = V
  Set Make = X
End Function

Sub Main()
  Console.Show
  Dim B As Box
  Dim K As Kid
  Dim K2 As Kid
  Dim A(1 To 2) As Box
  Set B = New Box
  Console.WriteLine "bounds " & B.Bounds
  B.Build
  Console.WriteLine "bounds " & B.Bounds
  Console.WriteLine "show " & B.Show
  B.ClearAll
  Console.WriteLine "bounds " & B.Bounds & " " & B.Count
  Set K = New Kid
  K.Name = "k"
  Set B.Value = K
  Set K = Nothing
  Console.WriteLine "object " & IsObject(B.Value) & " " & VarType(B.Value)
  Set K2 = B.Value
  Console.WriteLine "name " & K2.Name
  Set K2 = Nothing
  B.Value = 1
  Console.WriteLine "after " & B.Value
  B.Value = "kept"
  Change B.Value
  Console.WriteLine "byref " & B.Value
  Set A(2) = New Box
  A(2).Value = 12
  Console.WriteLine "element " & (A(2).Value * 2)
  Console.WriteLine "made " & (Make(20).Value + 1) & " " & Make("s").Value
  Console.WriteLine "compare " & (A(2).Value = 12) & " " & IsObject(A(2).Value) & " " & (Make(1).Value < A(2).Value)
  Console.WriteLine "done"
End Sub
