Attribute VB_Name = "Program"
Option Explicit
'Int, Fix, Abs and Round of a typed whole number give its type, a Boolean's an Integer (VB6, measured 2026-12-20);
'the value is still worked out in 64 bits (agent's verdict, reviewed; T45 item 4).
Dim B As Byte, I As Integer, L As Long, F As Boolean, LL As LongLong
Dim VB As Variant, VI As Variant, VL As Variant, VF As Variant, VE As Variant

'The type and value a Variant gets.
Function TN(V As Variant) As String
  TN = TypeName(V) & " " & CStr(V)
End Function

Sub Main()
  Dim X As LongLong, V As Variant
  Console.Show
  B = 200: I = -300: L = -70000: F = True: LL = -5000000000
  VB = B: VI = I: VL = L: VF = F
  Console.WriteLine "B " & TN(Int(B)) & " | " & TN(Fix(B)) & " | " & TN(Abs(B)) & " | " & TN(Round(B)) & " | " & TN(Round(B, 2))
  Console.WriteLine "I " & TN(Int(I)) & " | " & TN(Fix(I)) & " | " & TN(Abs(I)) & " | " & TN(Round(I)) & " | " & TN(Round(I, 2))
  Console.WriteLine "L " & TN(Int(L)) & " | " & TN(Fix(L)) & " | " & TN(Abs(L)) & " | " & TN(Round(L)) & " | " & TN(Round(L, 2))
  Console.WriteLine "F " & TN(Int(F)) & " | " & TN(Fix(F)) & " | " & TN(Abs(F)) & " | " & TN(Round(F)) & " | " & TN(Round(F, 2))
  Console.WriteLine "LL " & TN(Int(LL)) & " | " & TN(Fix(LL)) & " | " & TN(Abs(LL)) & " | " & TN(Round(LL)) & " | " & TN(Round(LL, 2))
  Console.WriteLine "VB " & TN(Int(VB)) & " | " & TN(Fix(VB)) & " | " & TN(Abs(VB)) & " | " & TN(Round(VB)) & " | " & TN(Round(VB, 2))
  Console.WriteLine "VI " & TN(Int(VI)) & " | " & TN(Fix(VI)) & " | " & TN(Abs(VI)) & " | " & TN(Round(VI)) & " | " & TN(Round(VI, 2))
  Console.WriteLine "VL " & TN(Int(VL)) & " | " & TN(Fix(VL)) & " | " & TN(Abs(VL)) & " | " & TN(Round(VL)) & " | " & TN(Round(VL, 2))
  Console.WriteLine "VF " & TN(Int(VF)) & " | " & TN(Fix(VF)) & " | " & TN(Abs(VF)) & " | " & TN(Round(VF)) & " | " & TN(Round(VF, 2))
  Console.WriteLine "VE " & TN(Int(VE)) & " | " & TN(Fix(VE)) & " | " & TN(Abs(VE)) & " | " & TN(Round(VE)) & " | " & TN(Round(VE, 2))
  Console.WriteLine "direct " & TypeName(Abs(I)) & " " & TypeName(Int(L)) & " " & TypeName(Fix(B)) & " " & TypeName(Round(I)) & " " & TypeName(Abs(F)) & " " & VarType(Round(B))
  I = 100
  V = Round(I): Console.WriteLine "V = Round(I) " & TN(V)
  Console.WriteLine "Round(I) * 1000 " & TN(Round(I) * 1000)
  Console.WriteLine "Abs(B) * 2 " & TN(Abs(B) * 2)
  Console.WriteLine "Abs(I) + 1& " & TN(Abs(I) + 1&)
  I = 20000
  Console.WriteLine "Round(I) + Round(I) " & TN(Round(I) + Round(I))
  I = -32768
  Console.WriteLine "Round(-32768%) " & TN(Round(I)) & " | " & TN(Fix(I))
  'UBE's 64-bit rule: VB6 gives error 6 for these.
  I = 100
  Console.WriteLine "Abs(I) * 1000 " & TN(Abs(I) * 1000)
  I = 20000
  Console.WriteLine "Abs(I) + Abs(I) " & TN(Abs(I) + Abs(I))
  I = -32768
  Console.WriteLine "Abs(-32768%) " & TN(Abs(I))
  L = -2147483647 - 1
  X = Abs(L)
  Console.WriteLine "Abs(smallest Long) " & TN(Abs(L)) & " | X&& " & X
End Sub
