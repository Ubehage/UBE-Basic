Option Explicit
Const K1 As Boolean = (1E+20 > 1@)
Const K2 As Boolean = (1@ < 1E+20)
Const K3 As Boolean = (0@ < 0.00001)
#If 1E+20 > 1@ Then
Const K5 As Long = 1
#Else
Const K5 As Long = 0
#End If
#If 0.00001 > 0@ Then
Const K6 As Long = 1
#Else
Const K6 As Long = 0
#End If
Sub Main()
  Dim C As Currency
  Dim D As Double
  Dim G As Single
  Dim S As String
  Dim V As Variant
  Dim W As Variant
  Console.Show
  On Error Resume Next
  Console.WriteLine "K " & K1 & " " & K2 & " " & K3 & " " & K5 & " " & K6
  C = 1@
  Console.WriteLine "1E20 > C " & (1E+20 > C): Console.WriteLine "e " & Err.Number: Err.Clear
  Console.WriteLine "C < 1E20 " & (C < 1E+20): Console.WriteLine "e " & Err.Number: Err.Clear
  Console.WriteLine "C = 1E20 " & (C = 1E+20): Console.WriteLine "e " & Err.Number: Err.Clear
  Console.WriteLine "C <> 1E20 " & (C <> 1E+20): Console.WriteLine "e " & Err.Number: Err.Clear
  Console.WriteLine "C <= 1E20 " & (C <= 1E+20): Console.WriteLine "e " & Err.Number: Err.Clear
  Console.WriteLine "C >= -1E20 " & (C >= -1E+20): Console.WriteLine "e " & Err.Number: Err.Clear
  D = 1E+20
  Console.WriteLine "D > C " & (D > C): Console.WriteLine "e " & Err.Number: Err.Clear
  Console.WriteLine "C > D " & (C > D): Console.WriteLine "e " & Err.Number: Err.Clear
  G = 1E+20
  Console.WriteLine "G > C " & (G > C): Console.WriteLine "e " & Err.Number: Err.Clear
  C = 0@: D = 0.00001
  Console.WriteLine "C(0) < D(0.00001) " & (C < D) & " = " & (C = D): Console.WriteLine "e " & Err.Number: Err.Clear
  C = 0.0001@: D = 0.00005
  Console.WriteLine "C(0.0001) > D(0.00005) " & (C > D) & " = " & (C = D): Console.WriteLine "e " & Err.Number: Err.Clear
  D = 0.00015
  Console.WriteLine "C(0.0001) < D(0.00015) " & (C < D) & " = " & (C = D): Console.WriteLine "e " & Err.Number: Err.Clear
  C = 1@
  S = "922337203685478"
  Console.WriteLine "S > C " & (S > C): Console.WriteLine "e " & Err.Number: Err.Clear
  Console.WriteLine "C < S " & (C < S): Console.WriteLine "e " & Err.Number: Err.Clear
  Console.WriteLine "C = S " & (C = S): Console.WriteLine "e " & Err.Number: Err.Clear
  S = "1E20"
  Console.WriteLine "S1E20 > C " & (S > C): Console.WriteLine "e " & Err.Number: Err.Clear
  S = "abc"
  Console.WriteLine "Sabc > C " & (S > C): Console.WriteLine "e " & Err.Number: Err.Clear
  C = 0@: S = "0.00001"
  Console.WriteLine "C(0) < S(0.00001) " & (C < S) & " = " & (C = S): Console.WriteLine "e " & Err.Number: Err.Clear
  C = 1@
  Console.WriteLine "lit S > C " & ("922337203685478" > C): Console.WriteLine "e " & Err.Number: Err.Clear
  V = C: W = 1E+20
  Console.WriteLine "VC < WD " & (V < W): Console.WriteLine "e " & Err.Number: Err.Clear
  V = 0@: W = 0.00001
  Console.WriteLine "V0@ < W0.00001 " & (V < W) & " = " & (V = W): Console.WriteLine "e " & Err.Number: Err.Clear
  V = C: W = "922337203685478"
  Console.WriteLine "VC < WS " & (V < W): Console.WriteLine "e " & Err.Number: Err.Clear
  V = 1E+20
  Console.WriteLine "V(1E20) > C " & (V > C): Console.WriteLine "e " & Err.Number: Err.Clear
  V = "922337203685478"
  Console.WriteLine "V(S) > C " & (V > C): Console.WriteLine "e " & Err.Number: Err.Clear
  Console.WriteLine "C + 1E20 " & (C + 1E+20): Console.WriteLine "e " & Err.Number: Err.Clear
  Console.WriteLine "TypeName(C + 0.5) " & TypeName(C + 0.5): Console.WriteLine "e " & Err.Number: Err.Clear
End Sub
