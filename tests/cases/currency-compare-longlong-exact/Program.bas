Attribute VB_Name = "Program"
Option Explicit
Const KBIG As LongLong = 9223372036854775807
Const KCONST1 = KBIG > 1@
Const KCONST2 = 922337203685478 > 922337203685477.5807@
Const KCONST3 = -922337203685478 < -922337203685477.5807@
Const KCONST4 = 922337203685477 = 922337203685477@

'All six comparisons of L and C, both orders, as text.
Function All(ByVal L As LongLong, ByVal C As Currency) As String
  Dim S As String
  S = IIf(L = C, "=", "-") & IIf(L <> C, "#", "-") & IIf(L < C, "<", "-") & IIf(L > C, ">", "-") & IIf(L <= C, "l", "-") & IIf(L >= C, "g", "-")
  S = S & " " & IIf(C = L, "=", "-") & IIf(C <> L, "#", "-") & IIf(C < L, "<", "-") & IIf(C > L, ">", "-") & IIf(C <= L, "l", "-") & IIf(C >= L, "g", "-")
  All = S
End Function

Sub Main()
  Dim L As LongLong
  Dim C As Currency
  Dim N As Long
  Dim B As Boolean
  Dim CMin As Currency
  Console.Show
  CMin = -922337203685477.5807@ - 0.0001@
  On Error Resume Next
  Console.WriteLine "max vs 1: " & All(9223372036854775807, 1@) & " err " & Err.Number
  Console.WriteLine "min vs 1: " & All(-9223372036854775807 - 1, 1@) & " err " & Err.Number
  Console.WriteLine "max vs max: " & All(9223372036854775807, 922337203685477.5807@) & " err " & Err.Number
  Console.WriteLine "min vs min: " & All(-9223372036854775807 - 1, CMin) & " err " & Err.Number
  Console.WriteLine "edge above: " & All(922337203685478, 922337203685477.5807@) & " err " & Err.Number
  Console.WriteLine "edge below: " & All(922337203685477, 922337203685477.5807@) & " err " & Err.Number
  Console.WriteLine "edge equal: " & All(922337203685477, 922337203685477@) & " err " & Err.Number
  Console.WriteLine "neg above: " & All(-922337203685477, CMin) & " err " & Err.Number
  Console.WriteLine "neg below: " & All(-922337203685478, CMin) & " err " & Err.Number
  Console.WriteLine "fraction: " & All(2, 1.9999@) & " err " & Err.Number
  Console.WriteLine "zero: " & All(0, -0.0001@) & " err " & Err.Number
  L = 9223372036854775807
  C = 1@
  B = (L > C)
  Console.WriteLine "variables: " & CStr(B) & " err " & Err.Number
  B = (C < 9223372036854775807)
  Console.WriteLine "literal: " & CStr(B) & " err " & Err.Number
  B = (KBIG >= C)
  Console.WriteLine "constant: " & CStr(B) & " err " & Err.Number
  B = (L + 0 > C * 1)
  Console.WriteLine "expressions: " & CStr(B) & " err " & Err.Number
  N = 2147483647
  B = (N > 214748.3647@)
  Console.WriteLine "long: " & CStr(B) & " " & CStr(N = 2147483647@) & " err " & Err.Number
  If L > C Then Console.WriteLine "if: greater"
  Console.WriteLine "constants: " & CStr(KCONST1) & " " & CStr(KCONST2) & " " & CStr(KCONST3) & " " & CStr(KCONST4) & " err " & Err.Number
End Sub
