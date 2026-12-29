Option Explicit

Private Sub Show(ByVal Name As String, V As Variant)
  If Err.Number <> 0 Then
    Console.WriteLine Name & " error " & Err.Number
  Else
    Console.WriteLine Name & " " & TypeName(V) & " " & CStr(V)
  End If
  Err.Clear
End Sub

Sub Main()
  Console.Show
  Dim S As String, P As String, I As Integer, L As Long, B As Byte, Q As Byte, F As Single, D As Double, C As Currency, T As Boolean
  Dim LL As LongLong, W As Long128, V As Variant
  On Error Resume Next
  S = "12": P = "2.5"
  I = 3: L = 3: B = 3: Q = 200: F = 1.5: D = 2.25: C = 1.5: T = True: LL = 3: W = 3
  V = Empty: V = S + I: Show "S + I", V
  V = Empty: V = I + S: Show "I + S", V
  V = Empty: V = S + L: Show "S + L", V
  V = Empty: V = S + B: Show "S + B", V
  V = Empty: V = S + Q: Show "S + Q", V
  V = Empty: V = S + F: Show "S + F", V
  V = Empty: V = F * "2": Show "F * ""2""", V
  V = Empty: V = "3" + F: Show """3"" + F", V
  V = Empty: V = S + D: Show "S + D", V
  V = Empty: V = S + C: Show "S + C", V
  V = Empty: V = S - C: Show "S - C", V
  V = Empty: V = C - S: Show "C - S", V
  V = Empty: V = S * C: Show "S * C", V
  V = Empty: V = C * S: Show "C * S", V
  V = Empty: V = S / C: Show "S / C", V
  V = Empty: V = S + T: Show "S + T", V
  V = Empty: V = S * T: Show "S * T", V
  V = Empty: V = T + "1": Show "T + ""1""", V
  V = Empty: V = S + LL: Show "S + LL", V
  V = Empty: V = S + W: Show "S + W", V
  V = Empty: V = S - I: Show "S - I", V
  V = Empty: V = I - S: Show "I - S", V
  V = Empty: V = S * I: Show "S * I", V
  V = Empty: V = I * S: Show "I * S", V
  V = Empty: V = S / I: Show "S / I", V
  V = Empty: V = I / S: Show "I / S", V
  V = Empty: V = "3" / I: Show """3"" / I", V
  V = Empty: V = S ^ I: Show "S ^ I", V
  V = Empty: V = 2 ^ S: Show "2 ^ S", V
  V = Empty: V = S ^ C: Show "S ^ C", V
  V = Empty: V = -S: Show "-S", V
  V = Empty: V = -"3": Show "-""3""", V
  V = Empty: V = P + I: Show "P + I", V
  V = Empty: V = P * I: Show "P * I", V
  V = Empty: V = -P: Show "-P", V
  V = Empty: V = "1" + 5: Show """1"" + 5", V
  V = Empty: V = (S + I) * 2: Show "(S + I) * 2", V
  V = Empty: V = "3000000000" + I: Show """3000000000"" + I", V
  V = Empty: V = "1e3" + 0: Show """1e3"" + 0", V
  V = Empty: V = " 4 " + I: Show """ 4 "" + I", V
  V = Empty: V = "&H10" + I: Show """&H10"" + I", V
  V = Empty: V = "&HFFFF" + 0: Show """&HFFFF"" + 0", V
  V = Empty: V = "&O17" + 0: Show """&O17"" + 0", V
  V = Empty: V = "+5" + 0: Show """+5"" + 0", V
  V = Empty: V = "1e-400" + 0: Show """1e-400"" + 0", V
End Sub
