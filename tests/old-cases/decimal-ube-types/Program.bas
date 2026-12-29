'Decimal arithmetic with UBE's own types and the results stored in other types (0.0.272): a LongLong or Long128
'operand is made a Decimal (a Long128 beyond one is error 6), a Decimal stored into a Long is rounded half to
'even, into a Double the nearest; a running sum of 0.1 stays exact. \, Mod and ^ (0.0.273) with a
'LongLong and a Long128: the Decimal rounded half to even to a whole number.
Option Explicit

'Writes a value with its VarType, or the error it gave.
Sub Show(ByVal Label As String, V As Variant, ByVal E As Long)
  If (E <> 0) Then
    Console.WriteLine Label & " err " & CStr(E)
  Else
    Console.WriteLine Label & " " & CStr(V) & " " & CStr(VarType(V))
  End If
End Sub

Sub Main()
  Dim V As Variant
  Dim D As Variant
  Dim LL As LongLong
  Dim W As Long128
  Dim L As Long
  Dim F As Double
  Dim I As Long
  Dim Sum As Variant
  Dim Plain As Double

  Console.Show
  On Error Resume Next
  D = CDec("2.5")
  LL = 9223372036854775807
  Err.Clear: V = D + LL: Show "dec + longlong", V, Err.Number
  Err.Clear: V = LL * D: Show "longlong * dec", V, Err.Number
  LL = -9223372036854775807 - 1
  Err.Clear: V = D - LL: Show "dec - smallest longlong", V, Err.Number
  W = 79228162514264337593543950335
  Err.Clear: V = W - D: Show "long128 max decimal - dec", V, Err.Number
  Err.Clear: V = W + D: Show "long128 max decimal + dec", V, Err.Number
  W = 79228162514264337593543950336
  Err.Clear: V = W - D: Show "long128 beyond decimal - dec", V, Err.Number
  W = -170141183460469231731687303715884105727
  Err.Clear: V = D * W: Show "dec * long128 near smallest", V, Err.Number
  W = 10000000000000000000000000000
  Err.Clear: V = D / W: Show "dec / long128 10^28", V, Err.Number
  Err.Clear: L = D + 1: Show "long = 3.5", L, Err.Number
  Err.Clear: L = D: Show "long = 2.5", L, Err.Number
  Err.Clear: L = CDec("-2.5") - 1: Show "long = -3.5", L, Err.Number
  Err.Clear: L = D * 1000000000: Show "long = 2.5E9", L, Err.Number
  Err.Clear: LL = D * 1000000000: Show "longlong = 2.5E9", LL, Err.Number
  Err.Clear: F = CDec(1) / 3: Show "double = 1/3", F, Err.Number
  Err.Clear: F = CDec("79228162514264337593543950335") * 1: Show "double = max", F, Err.Number
  Sum = CDec(0)
  Plain = 0
  For I = 1 To 10
    Sum = Sum + 0.1
    Plain = Plain + 0.1
  Next I
  Show "decimal sum of ten 0.1", Sum, 0
  Show "sum = 1", (Sum = 1), 0
  Show "double sum = 1", (Plain = 1), 0
  Err.Clear: V = D \ 2: Show "dec \ 2", V, Err.Number
  LL = 9223372036854775807
  Err.Clear: V = LL \ D: Show "longlong \ dec", V, Err.Number
  W = 1000000000000000000000000000000
  Err.Clear: V = W \ D: Show "long128 \ dec", V, Err.Number
  Err.Clear: V = W Mod CDec("7.5"): Show "long128 mod dec", V, Err.Number
  Err.Clear: V = CDec("9223372036854775807.5") \ 1: Show "dec beyond longlong \ 1", V, Err.Number
  Err.Clear: V = D Mod 2: Show "dec mod 2", V, Err.Number
  Err.Clear: V = D ^ 2: Show "dec ^ 2", V, Err.Number
End Sub
