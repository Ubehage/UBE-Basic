Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long

Private Function Make(ByVal Name As String) As Class1
  Set Make = New Class1
  Make.Name = Name
End Function

Private Function MakeV(ByVal Name As String) As Variant
  Set MakeV = Make(Name)
End Function

Private Sub Two(ByVal V As Variant, ByVal N As Long)
  Console.WriteLine "  two " & TypeName(V) & " " & N
End Sub

Private Sub TwoRef(V As Variant, ByVal N As Long)
  Console.WriteLine "  tworef " & TypeName(V) & " " & N
End Sub

Private Sub Many(ParamArray A() As Variant)
  Console.WriteLine "  many " & (UBound(A) + 1) & " " & TypeName(A(0)) & " " & TypeName(A(1))
End Sub

Private Sub TakeRef(X As Class1)
  Console.WriteLine "  takeref " & X.Name
  Set X = Nothing
End Sub

Private Sub Take(ByVal X As Class1)
  Console.WriteLine "  take " & X.Name
End Sub

Function Main() As Long
  Console.Show
  Dim V As Variant
  Dim W As Variant
  Dim X As Class1
  Dim Zero As Long
  Dim I As Long
  On Error Resume Next
  Console.WriteLine "== an argument's Variant ends on an error exit"
  Set X = Make("a")
  Two X, 1 \ Zero
  TwoRef X, 1 \ Zero
  Console.WriteLine "  " & Err.Number
  Err.Clear
  Set X = Nothing
  Console.WriteLine "== and after the call"
  Two Make("b"), 2
  TwoRef Make("b2"), 3
  Console.WriteLine "  next"
  Console.WriteLine "== a Function's Variant in a loop"
  For I = 1 To 3
    Console.WriteLine "  " & TypeName(MakeV("l" & I))
  Next I
  Console.WriteLine "== another class kept out"
  Set V = New Class2
  Set X = Make("c")
  Set X = V
  Console.WriteLine "  " & Err.Number & " " & X.Name
  Err.Clear
  Take V
  Console.WriteLine "  " & Err.Number
  Err.Clear
  V = 3
  Take V
  Console.WriteLine "  " & Err.Number
  Err.Clear
  Console.WriteLine "  " & (V Is Nothing)
  Console.WriteLine "  " & Err.Number
  Err.Clear
  Console.WriteLine "== the same object again"
  Set V = X
  Set V = V
  Set W = V
  Set V = W
  Console.WriteLine "  " & (V Is X) & " " & (W Is V)
  Set V = Nothing
  Console.WriteLine "  " & TypeName(V) & " " & IsObject(V) & " " & VarType(V)
  Set W = Nothing
  Set X = Nothing
  Console.WriteLine "== a ParamArray and a Variant in parentheses"
  Set X = Make("p")
  Many X, 1 \ Zero
  Console.WriteLine "  " & Err.Number
  Err.Clear
  Many X, Nothing, 5
  Set V = X
  TakeRef (V)
  Console.WriteLine "  " & TypeName(V)
  Set V = Nothing
  Set X = Nothing
  Console.WriteLine "main end"
End Function
