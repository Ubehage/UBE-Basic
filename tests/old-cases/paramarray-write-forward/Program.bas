' ParamArray elements written through (VB6, measured 2026-12-15): Mid on a String, a Long (nothing changes) and a
' Variant; Set through two ParamArrays and through a ByRef Variant; elements of a Variant array, of a Variant's
' array and of a dynamic array; P = P passed on ByRef; W = P reads live; arrays stored (458, 13); a field of an
' object is a copy; Null is 94. UBE checks an object's class at the Set (error 13 there), VB6 when the call returns.
Option Explicit
Dim G As Long
Sub Main()
  Dim L As Long, S As String, V As Variant, O As Thing, X(2) As Variant, H As Variant
  Dim Z() As Long, Q As Variant, T As Thing
  Console.Show
  On Error Resume Next
  S = "abc": MidIt S
  Console.WriteLine "1 " & S & " " & Err.Number: Err.Clear
  L = 123: MidIt L
  Console.WriteLine "2 " & L & " " & Err.Number: Err.Clear
  V = 456: MidIt V
  Console.WriteLine "3 " & V & " " & VarType(V) & " " & Err.Number: Err.Clear
  Set O = Nothing: SetDeep O
  Console.WriteLine "4 " & TypeName(O) & " " & Err.Number: Err.Clear
  Set O = Nothing: SetOther O
  Console.WriteLine "5 " & TypeName(O) & " " & Err.Number: Err.Clear
  X(1) = 5: SetFive X(1)
  Console.WriteLine "6 " & X(1) & " " & Err.Number: Err.Clear
  H = Array(1, 2, 3): SetFive H(1)
  Console.WriteLine "7 " & H(1) & " " & Err.Number: Err.Clear
  ReDim Z(2): Z(1) = 1: SetFive Z(1)
  Console.WriteLine "8 " & Z(1) & " " & Err.Number: Err.Clear
  L = 1: ByRefOn L
  Console.WriteLine "9 " & L & " " & Err.Number: Err.Clear
  V = "v": ByRefOn V
  Console.WriteLine "10 " & V & " " & Err.Number: Err.Clear
  G = 1: Whole G
  Console.WriteLine "11 " & G & " " & Err.Number: Err.Clear
  V = 1: SetArray V
  Console.WriteLine "12 " & VarType(V) & " " & UBound(V) & " " & Err.Number: Err.Clear
  L = 1: SetArray L
  Console.WriteLine "13 " & L & " " & Err.Number: Err.Clear
  ReDim Z(1): SetArray Z
  Console.WriteLine "14 " & UBound(Z) & " " & Z(0) & " " & Err.Number: Err.Clear
  V = Array(1, 2): Inner2 V
  Console.WriteLine "15 " & V(1) & " " & Err.Number: Err.Clear
  L = 1: Q = 0: TwoWays L, Q
  Console.WriteLine "16 " & L & " " & Q & " " & Err.Number: Err.Clear
  Set T = New Thing: T.Count = 3: SetFive T.Count
  Console.WriteLine "17 " & T.Count & " " & Err.Number: Err.Clear
  L = 1: ForwardQ L
  Console.WriteLine "18 " & L & " " & Err.Number: Err.Clear
  V = 1: ForwardQ V
  Console.WriteLine "19 " & V & " " & Err.Number: Err.Clear
  Set O = Nothing: ForwardSet O
  Console.WriteLine "20 " & TypeName(O) & " " & Err.Number: Err.Clear
  L = 1: SetNull L
  Console.WriteLine "21 " & L & " " & Err.Number: Err.Clear
  L = 1: ByValOn L
  Console.WriteLine "22 " & L & " " & Err.Number: Err.Clear
End Sub
Sub MidIt(ParamArray P())
  On Error Resume Next
  Mid(P(0), 2, 1) = "x"
  Console.WriteLine "  mid " & P(0) & " " & Err.Number
End Sub
Sub SetDeep(ParamArray P())
  On Error Resume Next
  SetObj P(0)
  Console.WriteLine "  deep " & TypeName(P(0)) & " " & Err.Number
End Sub
Sub SetObj(ParamArray P())
  On Error Resume Next
  Set P(0) = New Thing
  Console.WriteLine "  obj " & TypeName(P(0)) & " " & Err.Number
End Sub
Sub SetOther(ParamArray P())
  On Error Resume Next
  Set P(0) = New Other
  Console.WriteLine "  other " & TypeName(P(0)) & " " & Err.Number
End Sub
Sub SetFive(ParamArray P())
  On Error Resume Next
  P(0) = 50
  Console.WriteLine "  five " & P(0) & " " & Err.Number
End Sub
Sub ByRefOn(ParamArray P())
  On Error Resume Next
  AddTen P(0)
  Console.WriteLine "  byref " & P(0) & " " & Err.Number
End Sub
Sub AddTen(R As Variant)
  R = R & "0"
End Sub
Sub Whole(ParamArray P())
  Dim W As Variant
  G = 7
  W = P
  Console.WriteLine "  whole " & W(0) & " " & P(0)
End Sub
Sub SetArray(ParamArray P())
  On Error Resume Next
  P(0) = Array(7, 8, 9)
  Console.WriteLine "  arr " & VarType(P(0)) & " " & Err.Number
End Sub
Sub Inner2(ParamArray P())
  On Error Resume Next
  P(0)(1) = 22
  Console.WriteLine "  inner " & P(0)(1) & " " & Err.Number
End Sub
Sub TwoWays(ParamArray P())
  P(0) = 2
  P(1) = P(0) + 1
End Sub
Sub ForwardQ(Q As Variant)
  SetFive Q
  Console.WriteLine "  q " & Q
End Sub
Sub ForwardSet(Q As Variant)
  On Error Resume Next
  SetObj Q
  Console.WriteLine "  fq " & TypeName(Q) & " " & Err.Number
End Sub
Sub SetNull(ParamArray P())
  On Error Resume Next
  P(0) = Null
  Console.WriteLine "  null " & VarType(P(0)) & " " & Err.Number
End Sub
Sub ByValOn(ParamArray P())
  On Error Resume Next
  TakeByVal P(0)
  Console.WriteLine "  byval " & P(0) & " " & Err.Number
End Sub
Sub TakeByVal(ByVal R As Variant)
  R = 99
End Sub
