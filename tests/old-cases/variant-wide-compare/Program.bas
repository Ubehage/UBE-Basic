' Variants holding numbers too large for some other type: a LongLong beyond a Currency's range compared with a
' Currency (no error: the larger is larger), and the smallest Long128 \ -1 and Mod -1 (VB6 has neither type: UBE's
' own; \ gives a Double, since the result does not fit, and Mod gives 0).
Option Explicit
Sub Main()
  Dim L As LongLong
  Dim C As Currency
  Dim W As Long128
  Dim A As Variant
  Dim B As Variant
  Dim R As Variant
  Console.Show
  On Error Resume Next
  L = 4611686018427387904
  C = 1.5
  A = L
  B = C
  Console.WriteLine "larger " & CStr(A > B) & " " & CStr(Err.Number)
  Err.Clear
  Console.WriteLine "smaller " & CStr(B < A) & " " & CStr(-A < B) & " " & CStr(Err.Number)
  Err.Clear
  Console.WriteLine "equal " & CStr(A = B) & " " & CStr(Err.Number)
  Err.Clear
  L = 922337203685477
  A = L
  C = 922337203685477.5807@
  B = C
  Console.WriteLine "near " & CStr(A < B) & " " & CStr(A = B) & " " & CStr(Err.Number)
  Err.Clear
  W = -170141183460469231731687303715884105727
  W = W - 1
  A = W
  R = A Mod -1
  Console.WriteLine "mod " & CStr(R) & " " & CStr(VarType(R)) & " " & CStr(Err.Number)
  Err.Clear
  R = A \ -1
  Console.WriteLine "div " & CStr(R) & " " & CStr(VarType(R)) & " " & CStr(Err.Number)
End Sub
