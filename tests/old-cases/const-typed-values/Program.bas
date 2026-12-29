Option Explicit
Const K1 = 5
Const K4 As Long = 5
Const K5 As Boolean = True
Const K6 As Byte = 5
Const KA = 5&
Const KB = 5%
Const KC = Not True
Const KD = True And False
Const KE = &HFF&
Const KF = K4
Const KG = K4 + 1
Const KH = K1 * 10000
Const KI = 32767 + 1
Const KJ = -32768
Const KK = Not K5
Const KL = K6 + 1
Const KM = -K6
Sub Main()
  Console.Show
  Console.WriteLine TypeName(KA) & " " & KA
  Console.WriteLine TypeName(KB) & " " & KB
  Console.WriteLine TypeName(KC) & " " & KC
  Console.WriteLine TypeName(KD) & " " & KD
  Console.WriteLine TypeName(KE) & " " & KE
  Console.WriteLine TypeName(KF) & " " & KF
  Console.WriteLine TypeName(KG) & " " & KG
  Console.WriteLine TypeName(KH) & " " & KH
  Console.WriteLine TypeName(KI) & " " & KI
  Console.WriteLine TypeName(KJ) & " " & KJ
  Console.WriteLine TypeName(KK) & " " & KK
  Console.WriteLine TypeName(KL) & " " & KL
  Console.WriteLine TypeName(KM) & " " & KM
End Sub
