Attribute VB_Name = "Program"
'A Long128 compared with a Currency compares as Doubles (LANGUAGE.md, Long128): every operator, both orders, typed
'and in Variants, inside and beyond a Currency's range, negative too.
Option Explicit

'Returns T or F.
Function B(ByVal Truth As Boolean) As String
  If Truth Then B = "T" Else B = "F"
End Function

'Writes six comparisons of A and C, each order, typed and in Variants (< <= > >= = <> of A with C, then of C with A).
Sub Both(ByVal Name As String, ByVal A As Long128, ByVal C As Currency)
  Dim V As Variant
  Dim W As Variant
  Dim S As String
  V = A
  W = C
  Err.Clear
  S = S & " " & B(A < C) & B(A <= C) & B(A > C) & B(A >= C) & B(A = C) & B(A <> C)
  S = S & " " & B(C < A) & B(C <= A) & B(C > A) & B(C >= A) & B(C = A) & B(C <> A)
  S = S & " " & B(V < C) & B(V <= C) & B(V > C) & B(V >= C) & B(V = C) & B(V <> C)
  S = S & " " & B(C < V) & B(C <= V) & B(C > V) & B(C >= V) & B(C = V) & B(C <> V)
  S = S & " " & B(A < W) & B(A <= W) & B(A > W) & B(A >= W) & B(A = W) & B(A <> W)
  S = S & " " & B(W < A) & B(W <= A) & B(W > A) & B(W >= A) & B(W = A) & B(W <> A)
  S = S & " " & B(V < W) & B(V <= W) & B(V > W) & B(V >= W) & B(V = W) & B(V <> W)
  S = S & " " & B(W < V) & B(W <= V) & B(W > V) & B(W >= V) & B(W = V) & B(W <> V)
  Console.WriteLine Name & S & " err " & CStr(Err.Number)
End Sub

Sub Main()
  Console.Show
  Both "large", 99999999999999999999, 1@
  Both "large negative", -99999999999999999999, -1@
  Both "largest Long128", 170141183460469231731687303715884105727, 922337203685477.5807@
  Both "smallest Long128", -170141183460469231731687303715884105728, (-922337203685477.5807@ - 0.0001@)
  Both "fraction", 5, 5.5@
  Both "fraction negative", -5, -5.5@
  Both "equal", 3, 3@
  Both "below largest Currency", 922337203685477, 922337203685477.5807@
  Both "above largest Currency", 922337203685478, 922337203685477.5807@
  Both "above smallest Currency", -922337203685477, (-922337203685477.5807@ - 0.0001@)
  Both "below smallest Currency", -922337203685478, (-922337203685477.5807@ - 0.0001@)
End Sub
