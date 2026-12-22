' Constants that double from 100 characters, with the most characters a String constant may have lowered to 1000
' for the test (-string-constant-limit): Full has exactly 1000, K4 would have 1600.
Option Explicit
Const K0 = "0123456789012345678901234567890123456789012345678901234567890123456789012345678901234567890123456789"
Const K1 = K0 & K0
Const K2 = K1 & K1
Const K3 = K2 & K2
Const Full = K3 & K1
Const K4 = K3 & K3

Function Main() As Long
  Main = Len(Full)
End Function
