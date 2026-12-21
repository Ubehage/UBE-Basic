Option Explicit
Option Base 1
'Linux's version: Linux has no oleaut32, so the program reads the bounds from the SAFEARRAY part of the Variant's
'array block itself, as SafeArrayGetLBound and SafeArrayGetUBound read them on Windows (from 24 the count, then the
'lower bound, 4 bytes each). Array under Option Base 1: the lower bound 1 is UBE's and the SAFEARRAY's.

Sub Main()
  Dim V As Variant, P As LongPtr, L As Long, U As Long
  Console.Show
  V = Array("x", "y")
  P = PeekLongPtr(VarPtr(V) + 8)
  L = PeekLong(P + 28)
  U = L + PeekLong(P + 24) - 1
  Console.WriteLine L & " " & U & " " & LBound(V) & " " & UBound(V)
End Sub
