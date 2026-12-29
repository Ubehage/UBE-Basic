' Arrays passed themselves to a ByRef Variant parameter as the library sees them (0.0.181): VarType, TypeName,
' IsArray, IsEmpty, LBound, UBound, Join, a copy into a Variant and into a typed array, a ByVal copy, a
' never-dimensioned array dimensioned through the parameter, and Preserve through two calls. VB6's output,
' measured 2026-12-15.
Option Explicit
Dim M(1 To 2, 0 To 2) As Double
Sub Main()
  Dim S(1 To 3) As String
  Dim D() As Long
  Dim E() As Integer
  Console.Show
  On Error Resume Next
  S(1) = "a": S(2) = "b": S(3) = "c"
  Look S
  ReDim D(4)
  D(4) = 9
  Look D
  M(2, 1) = 2.5
  Look M
  LookEmpty E
  Console.WriteLine "E " & UBound(E) & " " & E(1)
  Console.WriteLine "S " & S(1) & " " & D(0) & " " & M(1, 1)
  Twice D
  Console.WriteLine "T " & UBound(D) & " " & D(1) & " " & D(4)
End Sub
Sub Look(P As Variant)
  Dim W As Variant
  Dim L() As Long
  On Error Resume Next
  Console.WriteLine VarType(P) & " " & TypeName(P) & " " & IsArray(P) & " " & IsEmpty(P) & " " & Err.Number
  Err.Clear
  Console.WriteLine "  " & LBound(P) & " " & UBound(P) & " " & UBound(P, 2) & " " & Err.Number
  Err.Clear
  Console.WriteLine "  [" & Join(P, "-") & "] " & Err.Number
  Err.Clear
  W = P
  W(1) = 77
  Copy P
  Console.WriteLine "  " & VarType(W) & " " & UBound(W) & " " & Err.Number
  Err.Clear
  L = P
  Console.WriteLine "  L " & UBound(L) & " " & Err.Number
  Err.Clear
End Sub
Sub LookEmpty(P As Variant)
  On Error Resume Next
  Console.WriteLine VarType(P) & " " & TypeName(P) & " " & IsArray(P) & " " & Err.Number
  Console.WriteLine "  " & UBound(P) & " " & Err.Number
  Err.Clear
  ReDim P(1 To 2)
  P(2) = 40000
  Console.WriteLine "  " & UBound(P) & " " & P(2) & " " & Err.Number
End Sub
Sub Copy(ByVal P As Variant)
  P(1) = 55
End Sub
Sub Twice(P As Variant)
  Once P
  P(1) = P(4) + 1
End Sub
Sub Once(Q As Variant)
  ReDim Preserve Q(6)
  Q(5) = 3
End Sub
