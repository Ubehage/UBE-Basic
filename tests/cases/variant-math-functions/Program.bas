' Fix, Int, Abs, Sgn, Round and Str of a Variant (0.0.108), as VB6 (measured 2026-12-12): the result keeps the
' Variant's type (Byte, Integer, Long, Single, Double, Currency, Date), a Boolean or Empty gives an Integer, a
' String is read as a Double (with a point, the owner's rule), Null gives Null (Sgn: error 94), a String that
' is no number error 13. Abs of the Integer -32768 is a Long; of the Long -2147483648 a LongLong in UBE (VB6:
' a Double). A Date result is shown as its number. Err is kept.
Option Explicit
Private Sub Report(ByVal Title As String, ByVal V As Variant)
  If IsNull(V) Then
    Console.WriteLine Title & ": err=" & Err.Number & " VarType=" & VarType(V) & " [Null]"
  ElseIf VarType(V) = 7 Then
    Console.WriteLine Title & ": err=" & Err.Number & " VarType=7 [" & CDbl(V) & "]"
  Else
    Console.WriteLine Title & ": err=" & Err.Number & " VarType=" & VarType(V) & " [" & V & "]"
  End If
  Err.Clear
End Sub

Private Sub Try(ByVal Title As String, ByVal Which As Long, V As Variant)
  Dim R As Variant
  On Error Resume Next
  R = "none"
  Select Case Which
    Case 1
      R = Fix(V)
    Case 2
      R = Int(V)
    Case 3
      R = Abs(V)
    Case 4
      R = Sgn(V)
    Case 5
      R = Round(V)
    Case 6
      R = Round(V, 1)
    Case 7
      R = Str(V)
  End Select
  Report Title, R
End Sub

Sub Main()
  Console.Show
  Dim V As Variant, I As Long, Names(1 To 7) As String, By As Byte, N As Integer, L As Long, S As Single, D As Double, C As Currency
  On Error Resume Next
  Names(1) = "Fix": Names(2) = "Int": Names(3) = "Abs": Names(4) = "Sgn": Names(5) = "Round": Names(6) = "Round1": Names(7) = "Str"
  For I = 1 To 7
    V = Empty: Try Names(I) & " Empty", I, V
    V = Null: Try Names(I) & " Null", I, V
    V = True: Try Names(I) & " True", I, V
    V = False: Try Names(I) & " False", I, V
    By = 200: V = By: Try Names(I) & " Byte", I, V
    N = -7: V = N: Try Names(I) & " Integer", I, V
    N = -32768: V = N: Try Names(I) & " Integer min", I, V
    L = -70000: V = L: Try Names(I) & " Long", I, V
    S = -2.75: V = S: Try Names(I) & " Single", I, V
    D = -2.75: V = D: Try Names(I) & " Double", I, V
    C = -2.75: V = C: Try Names(I) & " Currency", I, V
    V = CDate(-2.75): Try Names(I) & " Date neg", I, V
    V = CDate(36926.75): Try Names(I) & " Date", I, V
    V = "-2.75": Try Names(I) & " String", I, V
    V = "2": Try Names(I) & " String whole", I, V
    V = "x": Try Names(I) & " String x", I, V
    Report Names(I) & " after x", 0
  Next
  V = 3.9: Report "Fix 3.9", Fix(V)
  V = 0.5: Report "Sgn 0.5", Sgn(V)
  V = 1.5: Report "Str 1.5", Str(V)
  V = 2.5: Report "Round 2.5", Round(V)
  V = 3.5: Report "Round 3.5", Round(V)
  V = 1.125: Report "Round 1.125 2", Round(V, 2)
  V = 1.5: Report "Round 23", Round(V, 23)
  Report "after 23", 0
  L = -2147483647: L = L - 1: V = L: Report "Abs Long min", Abs(V)
  V = -1.5: Report "inline", Abs(V) * 2 & "|" & Fix(V) + Int(V)
  V = 3.9: Err.Number = 11: D = Fix(V): Report "Err kept", D
End Sub
