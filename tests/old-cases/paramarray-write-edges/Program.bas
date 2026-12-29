' ParamArray elements written through (VB6, measured 2026-12-15): 500 levels passed on, a class's method, a
' record's members, the same variable twice, a swap, a Function, an array in an element of a Variant's array,
' live reads. VB6 does not lock an array while its element is in a ParamArray (ReDim and a new value go
' through, and the store lands in given-back memory); UBE locks it, as for a ByRef parameter: error 10 (4, 7).
Option Explicit
Private Type Rec
  L As Long
  V As Variant
  S As String
End Type
Dim G As Long
Dim Z() As Long
Dim MV As Variant
Sub Main()
  Dim L As Long, K As Long, R As Rec, T As Thing, V As Variant, I As Long, H As Variant
  Console.Show
  On Error Resume Next
  L = 0: Deep 500, L
  Console.WriteLine "1 " & L & " " & Err.Number: Err.Clear
  Set T = New Thing: L = 1: T.SetIt L
  Console.WriteLine "2 " & L & " " & Err.Number: Err.Clear
  R.L = 1: R.V = "a": R.S = "b": SetAll R.L, R.V, R.S
  Console.WriteLine "3 " & R.L & " " & R.V & " " & R.S & " " & Err.Number: Err.Clear
  ReDim Z(2): Z(1) = 4: Grow Z(1)
  Console.WriteLine "4 " & UBound(Z) & " " & Z(1) & " " & Err.Number: Err.Clear
  L = 1: Same L, L
  Console.WriteLine "5 " & L & " " & Err.Number: Err.Clear
  MV = Array(1, 2, 3): Locked MV(1)
  Console.WriteLine "7 " & UBound(MV) & " " & MV(1) & " " & Err.Number: Err.Clear
  L = 3: K = 4: Swap L, K
  Console.WriteLine "8 " & L & " " & K & " " & Err.Number: Err.Clear
  V = 5: Console.WriteLine "9 " & Twice(V) & " " & V & " " & Err.Number: Err.Clear
  For I = 1 To 3
    L = I: Deep 2, L
    Console.WriteLine "10 " & L
  Next I
  H = Array(Array(1, 2), 3): Nest H(0)
  Console.WriteLine "11 " & H(0)(1) & " " & Err.Number: Err.Clear
  L = 1: Console.WriteLine "12 " & Count(L, L, L) & " " & L & " " & Err.Number: Err.Clear
End Sub
Sub Deep(ByVal N As Long, ParamArray P())
  If N > 0 Then
    Deep N - 1, P(0)
  Else
    P(0) = P(0) + 1
  End If
End Sub
Sub SetAll(ParamArray P())
  P(0) = 2
  P(1) = "x"
  P(2) = P(2) & "y"
End Sub
Sub Grow(ParamArray P())
  On Error Resume Next
  ReDim Z(5)
  Console.WriteLine "  grow " & Err.Number
  Err.Clear
  P(0) = 9
End Sub
Sub Same(ParamArray P())
  P(0) = 5
  Console.WriteLine "  same " & P(1)
End Sub
Sub Locked(ParamArray P())
  On Error Resume Next
  MV = 5
  Console.WriteLine "  locked " & Err.Number
  Err.Clear
  P(0) = 8
End Sub
Sub Swap(ParamArray P())
  Dim W As Variant
  W = P(0)
  P(0) = P(1)
  P(1) = W
End Sub
Function Twice(ParamArray P()) As Long
  P(0) = P(0) * 2
  Twice = P(0)
End Function
Sub Nest(ParamArray P())
  P(0)(1) = 20
End Sub
Function Count(ParamArray P()) As Long
  P(0) = P(0) + 1
  P(1) = P(1) + 1
  P(2) = P(2) + 1
  Count = P(0)
End Function
