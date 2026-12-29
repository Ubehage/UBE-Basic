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
  Dim S As String, I As Integer, L As Long, F As Single, D As Double, C As Currency, T As Boolean, Dt As Date
  Dim LL As LongLong, V As Variant
  On Error Resume Next
  S = "12"
  I = 3: L = 3: F = 16777216: D = 2.25: C = 3: T = True: Dt = #1/2/2000#: LL = 12
  V = Empty: V = S > I: Show "S > I", V
  V = Empty: V = S < L: Show "S < L", V
  V = Empty: V = S = D: Show "S = D", V
  V = Empty: V = I = S: Show "I = S", V
  V = Empty: V = I <> S: Show "I <> S", V
  V = Empty: V = I >= S: Show "I >= S", V
  V = Empty: V = I <= S: Show "I <= S", V
  V = Empty: V = S <= 12: Show "S <= 12", V
  V = Empty: V = S >= 12.5: Show "S >= 12.5", V
  V = Empty: V = S = LL: Show "S = LL", V
  V = Empty: V = "9" > I: Show """9"" > I", V
  V = Empty: V = "9" > 10: Show """9"" > 10", V
  V = Empty: V = "-5" = -5: Show """-5"" = -5", V
  V = Empty: V = " 4 " = 3: Show """ 4 "" = 3", V
  V = Empty: V = 5 = "5": Show "5 = ""5""", V
  V = Empty: V = "16777217" = F: Show """16777217"" = F", V
  V = Empty: V = F = "16777217": Show "F = ""16777217""", V
  V = Empty: V = "16777217" > F: Show """16777217"" > F", V
  V = Empty: V = "0.1" = CSng(0.1): Show """0.1"" = CSng(0.1)", V
  V = Empty: V = S <> C: Show "S <> C", V
  V = Empty: V = C = S: Show "C = S", V
  V = Empty: V = "3" = C: Show """3"" = C", V
  V = Empty: V = "0.00005" = 0@: Show """0.00005"" = 0@", V
  V = Empty: V = "0.00015" = 0.0002@: Show """0.00015"" = 0.0002@", V
  V = Empty: V = "1e300" > C: Show """1e300"" > C", V
  V = Empty: V = "1e300" > L: Show """1e300"" > L", V
  V = Empty: V = S > T: Show "S > T", V
  V = Empty: V = T = S: Show "T = S", V
  V = Empty: V = "True" = T: Show """True"" = T", V
  V = Empty: V = "-1" = T: Show """-1"" = T", V
  V = Empty: V = "false" = False: Show """false"" = False", V
  V = Empty: V = "True" <> True: Show """True"" <> True", V
  V = Empty: V = True < "0": Show "True < ""0""", V
  V = Empty: V = "0" = T: Show """0"" = T", V
  V = Empty: V = "0.4" = T: Show """0.4"" = T", V
  V = Empty: V = (I > 1) = "True": Show "(I > 1) = ""True""", V
  V = Empty: V = "1e300" = T: Show """1e300"" = T", V
  V = Empty: V = "2000-01-02" = Dt: Show """2000-01-02"" = Dt", V
  V = Empty: V = Dt = "2000-01-02": Show "Dt = ""2000-01-02""", V
  V = Empty: V = "36527" = Dt: Show """36527"" = Dt", V
  V = Empty: V = Dt = "36527": Show "Dt = ""36527""", V
  V = Empty: V = S = Dt: Show "S = Dt", V
  V = Empty: V = Dt > S: Show "Dt > S", V
  V = Empty: V = Dt > "12:00:00": Show "Dt > ""12:00:00""", V
  V = Empty: V = "2000-01-02 12:00" > Dt: Show """2000-01-02 12:00"" > Dt", V
  V = Empty: V = "10" > "9": Show """10"" > ""9""", V
  V = Empty: V = "a" < "b": Show """a"" < ""b""", V
End Sub
