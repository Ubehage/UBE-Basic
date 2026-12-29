' Constants made of constants that double 40 times (82 characters times 2^40): the compiler runs out of memory
' before the end and must say so at the constant, not crash, hang or make a program.
Option Explicit
Const K0 = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789abcdefghijklmnopqrstuvwxyz0123456789"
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
Const K21 = K20 & K20
Const K22 = K21 & K21
Const K23 = K22 & K22
Const K24 = K23 & K23
Const K25 = K24 & K24
Const K26 = K25 & K25
Const K27 = K26 & K26
Const K28 = K27 & K27
Const K29 = K28 & K28
Const K30 = K29 & K29
Const K31 = K30 & K30
Const K32 = K31 & K31
Const K33 = K32 & K32
Const K34 = K33 & K33
Const K35 = K34 & K34
Const K36 = K35 & K35
Const K37 = K36 & K36
Const K38 = K37 & K37
Const K39 = K38 & K38
Const K40 = K39 & K39

Sub Main()
  Console.Show
  Console.WriteLine Len(K40)
End Sub
