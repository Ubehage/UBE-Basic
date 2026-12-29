Option Explicit
Sub Main()
  Dim C As Currency
  Dim D As Double
  Dim G As Single
  Dim S As String
  Dim V As Variant
  Dim W As Variant
  Console.Show
  On Error Resume Next
  C = 0@
  V = "0.00001"
  Console.WriteLine "VS(0.00001) > C0 " & (V > C) & " = " & (V = C) & " e " & Err.Number: Err.Clear
  V = 0.00001
  Console.WriteLine "VD(0.00001) > C0 " & (V > C) & " = " & (V = C) & " e " & Err.Number: Err.Clear
  V = 0@: D = 0.00001
  Console.WriteLine "VC0 < D " & (V < D) & " = " & (V = D) & " e " & Err.Number: Err.Clear
  V = 0@: W = "0.00001"
  Console.WriteLine "VC0 < WS " & (V < W) & " = " & (V = W) & " e " & Err.Number: Err.Clear
  G = 0.00001
  Console.WriteLine "G > C0 " & (G > C) & " = " & (G = C) & " e " & Err.Number: Err.Clear
  V = CSng(0.00001)
  Console.WriteLine "VG > C0 " & (V > C) & " = " & (V = C) & " e " & Err.Number: Err.Clear
  C = 922337203685477.5807@
  D = 922337203685477.5807
  Console.WriteLine "Cmax = D " & (C = D) & " < " & (C < D) & " > " & (C > D) & " e " & Err.Number: Err.Clear
  D = 922337203685478#
  Console.WriteLine "Cmax vs D 922337203685478 = " & (C = D) & " < " & (C < D) & " e " & Err.Number: Err.Clear
  C = -922337203685477.5807@ - 0.0001@
  D = -922337203685477.5808
  Console.WriteLine "Cmin = D " & (C = D) & " > " & (C > D) & " < " & (C < D) & " e " & Err.Number: Err.Clear
  D = -1E+20
  Console.WriteLine "Cmin > -1E20 " & (C > D) & " e " & Err.Number: Err.Clear
  C = 1@
  S = "1E20"
  V = 1E+20
  Console.WriteLine "C < V(1E20) " & (C < V) & " e " & Err.Number: Err.Clear
  V = 1@: W = 1E+20
  Console.WriteLine "V1@ < W1E20 " & (V < W) & " = " & (V = W) & " e " & Err.Number: Err.Clear
  V = 1@: W = -1E+20
  Console.WriteLine "V1@ > W-1E20 " & (V > W) & " e " & Err.Number: Err.Clear
  D = 1.00005
  C = 1@
  Console.WriteLine "C1 vs D1.00005 = " & (C = D) & " < " & (C < D) & " e " & Err.Number: Err.Clear
  C = 1.0001@
  Console.WriteLine "C1.0001 vs D1.00005 = " & (C = D) & " e " & Err.Number: Err.Clear
  Console.WriteLine "end"
End Sub
