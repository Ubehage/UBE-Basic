' A ParamArray's elements are the caller's variables (VB6, measured 2026-12-15): a store converts to the
' variable's type and reaches it at once (13, 6 and the variable kept), reads are live, (L) and L + 0 are copies,
' elements of arrays, Strings, a Variant's array, objects, whole arrays, passing on ByRef and to another ParamArray.
Option Explicit
Dim M As Long
Sub Main()
  Dim L As Long, S As String, V As Variant, D As Double, B As Byte
  Dim A(1 To 3) As Long, O As Thing, W As Variant, I As Integer
  Console.Show
  On Error Resume Next
  L = 1: SetFirst 99, L
  Console.WriteLine "1 " & L & " " & Err.Number: Err.Clear
  L = 1: SetFirst "7", L
  Console.WriteLine "2 " & L & " " & Err.Number: Err.Clear
  L = 1: SetFirst "x", L
  Console.WriteLine "3 " & L & " " & Err.Number: Err.Clear
  B = 1: SetFirst 300, B
  Console.WriteLine "4 " & B & " " & Err.Number: Err.Clear
  L = 1: SetFirst 99, (L)
  Console.WriteLine "5 " & L & " " & Err.Number: Err.Clear
  L = 1: SetFirst 99, L + 0
  Console.WriteLine "6 " & L & " " & Err.Number: Err.Clear
  A(2) = 1: SetFirst 42, A(2)
  Console.WriteLine "7 " & A(2) & " " & Err.Number: Err.Clear
  S = "a": Append S
  Console.WriteLine "8 " & S & " " & Err.Number: Err.Clear
  M = 1: Both M
  Console.WriteLine "9 " & M & " " & Err.Number: Err.Clear
  V = A: SetInner V
  Console.WriteLine "10 " & V(1) & " " & Err.Number: Err.Clear
  Set O = Nothing: SetObj O
  Console.WriteLine "11 " & TypeName(O) & " " & Err.Number: Err.Clear
  L = 1: PassOn L
  Console.WriteLine "12 " & L & " " & Err.Number: Err.Clear
  L = 1: Nested L
  Console.WriteLine "13 " & L & " " & Err.Number: Err.Clear
  A(1) = 0: WholeArray A
  Console.WriteLine "14 " & A(1) & " " & Err.Number: Err.Clear
  L = 1: Kinds L, S, D, V, 5, A(1)
  Err.Clear
  D = 1.5: SetFirst 2.25, D
  Console.WriteLine "15 " & D & " " & Err.Number: Err.Clear
  I = 1: SetFirst 40000, I
  Console.WriteLine "16 " & I & " " & Err.Number: Err.Clear
  W = 1: SetFirst "s", W
  Console.WriteLine "17 " & W & " " & VarType(W) & " " & Err.Number: Err.Clear
  L = 1: SetEmpty L
  Console.WriteLine "18 " & L & " " & Err.Number: Err.Clear
  L = 1: SetFirst 5, 1, L
  Console.WriteLine "19 " & L & " " & Err.Number: Err.Clear
  L = 1: Copied L
  Console.WriteLine "20 " & L & " " & Err.Number: Err.Clear
End Sub
Sub SetFirst(ByVal X As Variant, ParamArray P())
  On Error Resume Next
  P(UBound(P)) = X
  Console.WriteLine "  in " & VarType(P(UBound(P))) & " " & Err.Number
End Sub
Sub Append(ParamArray P())
  P(0) = P(0) & "x"
End Sub
Sub Both(ParamArray P())
  M = 3
  Console.WriteLine "  read " & P(0)
  P(0) = 4
  Console.WriteLine "  M " & M
End Sub
Sub SetInner(ParamArray P())
  P(0)(1) = 77
End Sub
Sub SetObj(ParamArray P())
  Set P(0) = New Thing
End Sub
Sub PassOn(ParamArray P())
  Bump P(0)
End Sub
Sub Bump(Q As Variant)
  Q = Q + 10
End Sub
Sub Nested(ParamArray P())
  SetFirst 55, P(0)
End Sub
Sub WholeArray(ParamArray P())
  P(0)(1) = 9
End Sub
Sub Kinds(ParamArray P())
  Dim K As Long
  For K = 0 To UBound(P)
    Console.WriteLine "  k" & K & " " & VarType(P(K))
  Next K
End Sub
Sub SetEmpty(ParamArray P())
  On Error Resume Next
  P(0) = Empty
  Console.WriteLine "  e " & VarType(P(0)) & " " & Err.Number
End Sub
Sub Copied(ParamArray P())
  Dim W As Variant
  W = P
  W(0) = 8
  Console.WriteLine "  w " & W(0)
End Sub
