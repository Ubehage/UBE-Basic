' ReDim V(...) As New <class> of a Variant (0.0.186): as As <class>, an Object() (8201) whose elements are Nothing;
' New makes no object (VB6, measured 2026-12-15: TypeName Nothing, a Long stored into one is error 91).
Option Explicit
Sub Main()
  Dim W As Variant, O As Object, T As Thing
  Console.Show
  On Error Resume Next
  ReDim W(2) As New Thing
  Console.WriteLine "1 " & VarType(W) & " " & TypeName(W(1)) & " " & Err.Number: Err.Clear
  Set T = W(1)
  Console.WriteLine "2 " & (T Is Nothing) & " " & Err.Number: Err.Clear
  Set W(0) = New Thing
  Set T = W(0)
  T.Count = 4
  Console.WriteLine "3 " & TypeName(W(0)) & " " & Err.Number: Err.Clear
  ReDim Preserve W(3) As New Thing
  Set T = W(0)
  Console.WriteLine "4 " & TypeName(W(3)) & " " & T.Count & " " & UBound(W) & " " & Err.Number: Err.Clear
  ReDim W(1 To 2, 3) As New Thing
  Console.WriteLine "5 " & VarType(W) & " " & UBound(W, 2) & " " & (W(2, 3) Is Nothing) & " " & Err.Number: Err.Clear
  W(1, 1) = 5
  Console.WriteLine "6 " & Err.Number: Err.Clear
  Set W(1, 1) = O
  Console.WriteLine "7 " & Err.Number: Err.Clear
End Sub
