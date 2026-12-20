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
  Dim S As String, Dts As String, Tm As String, Dn As String, Dt As Date, V As Variant
  On Error Resume Next
  S = "12": Dts = "2000-01-02": Tm = "12:00:00": Dn = "36527"
  Dt = #1/2/2000#
  V = Empty: V = S + Dt: Show "S + Dt", V
  V = Empty: V = Dt + S: Show "Dt + S", V
  V = Empty: V = Dt - S: Show "Dt - S", V
  V = Empty: V = S - Dt: Show "S - Dt", V
  V = Empty: V = Dts + Dt: Show "Dts + Dt", V
  V = Empty: V = Dt + Dts: Show "Dt + Dts", V
  V = Empty: V = Dn + Dt: Show "Dn + Dt", V
  V = Empty: V = Dt + Tm: Show "Dt + Tm", V
  V = Empty: V = Tm + Dt: Show "Tm + Dt", V
  V = Empty: V = Dt - Dts: Show "Dt - Dts", V
  V = Empty: V = Dts - Dt: Show "Dts - Dt", V
  V = Empty: V = Dt - Tm: Show "Dt - Tm", V
  V = Empty: V = Dts + 1: Show "Dts + 1", V
  V = Empty: V = S * Dt: Show "S * Dt", V
  V = Empty: V = Dt * S: Show "Dt * S", V
  V = Empty: V = Dt / S: Show "Dt / S", V
  V = Empty: V = Dt * Tm: Show "Dt * Tm", V
  V = Empty: V = S ^ Dt: Show "S ^ Dt", V
  V = Empty: V = "1e300" + Dt: Show """1e300"" + Dt", V
  V = Empty: V = Dt + "1e300": Show "Dt + ""1e300""", V
  V = Empty: V = Dt - "1e300": Show "Dt - ""1e300""", V
  V = Empty: V = "-700000" + Dt: Show """-700000"" + Dt", V
  V = Empty: V = "1e300" = Dt: Show """1e300"" = Dt", V
  V = Empty: V = "abc" = Dt: Show """abc"" = Dt", V
  V = Empty: V = "abc" < Dt: Show """abc"" < Dt", V
  V = Empty: V = Dt = "": Show "Dt = """"", V
  V = Empty: V = "2000-02-30" = Dt: Show """2000-02-30"" = Dt", V
End Sub
