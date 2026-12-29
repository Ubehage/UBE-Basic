' A String constant of 85983233 spaces and a 1 read as a number (KS * 2): its text is copied to be read, and 750 MB of
' memory runs out there (string-const-operand-out-of-memory).
Option Explicit
Const K0 = "                                                                                  "
Const K1 = K0 & K0
Const K2 = K1 & K1
Const K3 = K2 & K2
Const K4 = K3 & K3
Const K5 = K4 & K4
Const K6 = K5 & K5
Const K7 = K6 & K6
Const K8 = K7 & K7
Const K9 = K8 & K8
Const K10 = K9 & K9
Const K11 = K10 & K10
Const K12 = K11 & K11
Const K13 = K12 & K12
Const K14 = K13 & K13
Const K15 = K14 & K14
Const K16 = K15 & K15
Const K17 = K16 & K16
Const K18 = K17 & K17
Const K19 = K18 & K18
Const K20 = K19 & K19
Const KS = K20 & "1"
Const N = KS * 2

Sub Main()
  If (N <> 2) Then Err.Raise 5
End Sub
