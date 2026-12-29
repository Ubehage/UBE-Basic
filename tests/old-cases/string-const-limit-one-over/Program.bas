' With -string-constant-limit 1000 a constant of exactly 1000 characters is made: its length is the exit code.
Option Explicit
Const K0 = "0123456789012345678901234567890123456789012345678901234567890123456789012345678901234567890123456789"
Const K1 = K0 & K0
Const K2 = K1 & K1
Const K3 = K2 & K2
Const Full = K3 & K1

Function Main() As Long
  Dim S As String
  S = Full
  Main = (Len(S) \ 100)
End Function
