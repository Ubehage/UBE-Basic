Option Explicit

Private Type Holder
  V As Variant
  Items(1) As Variant
End Type

Dim Kept As Variant
Dim X() As Variant

Sub Main()
  Dim V As Variant
  Dim A(1 To 3) As Long
  Dim R As Holder
  Dim T(1) As Holder
  Dim Inner(2) As Variant

  Console.Show
  On Error Resume Next
  'Three levels deep.
  Inner(1) = A
  V = Array(0, Inner)
  V(1)(1)(2) = 7
  Console.WriteLine "1 " & V(1)(1)(2) & " " & Err.Number
  Err.Clear
  'An element of a Variant array.
  ReDim X(2)
  X(1) = A
  X(1)(3) = 33
  Console.WriteLine "2 " & X(1)(3) & " " & Err.Number
  'The value makes X anew while the store waits: the store goes into the new X.
  X(1)(3) = Grow()
  Console.WriteLine "3 " & UBound(X) & " " & X(1)(3) & " " & Err.Number
  Err.Clear
  'A record's Variant, and an array of records.
  R.V = A
  R.V(2) = 22
  R.Items(0) = A
  R.Items(0)(1) = 11
  Console.WriteLine "4 " & R.V(2) & " " & R.Items(0)(1) & " " & Err.Number
  T(1).V = A
  T(1).V(3) = 13
  Console.WriteLine "5 " & T(1).V(3) & " " & Err.Number
  'A module's Variant, a ByRef and a ByVal parameter.
  Kept = A
  Kept(1) = 1
  Console.WriteLine "6 " & Kept(1)
  V = A
  ChangeIt V
  Console.WriteLine "7 " & V(2) & " " & UBound(V)
  ChangeVal V
  Console.WriteLine "8 " & V(2)
  'With.
  With R
    .V(1) = 5
    .Items(0)(2) = 6
  End With
  Console.WriteLine "9 " & R.V(1) & " " & R.Items(0)(2)
  'A Function's Variant is a copy: a store into it changes nothing.
  Gives()(1) = 5
  Console.WriteLine "10 " & Err.Number
  Err.Clear
  'The same array as the value.
  V = Array(1, 2)
  V(0) = V
  Console.WriteLine "11 " & VarType(V(0)) & " " & V(0)(1) & " " & UBound(V(0))
End Sub

Function Grow() As Long
  ReDim X(5)
  X(1) = Array(0, 0, 0, 0)
  Grow = 99
End Function

Function Gives() As Variant
  Gives = Array(1, 2)
End Function

Sub ChangeIt(P As Variant)
  P(2) = 42
End Sub

Sub ChangeVal(ByVal P As Variant)
  P(2) = 0
End Sub
