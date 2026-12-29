Option Explicit
Sub T(ByVal Label As String, ByVal S As String)
  If Err.Number <> 0 Then
    Console.WriteLine "Str " & Label & "|err " & Err.Number
    Err.Clear
  Else
    Console.WriteLine "Str " & Label & "|[" & S & "]"
  End If
End Sub
Sub Main()
  Console.Show
  Dim D As Double, F As Single, Z As Double, S As String, I As Integer, L As Long, Y As Byte, B As Boolean, Q As LongLong
  On Error Resume Next
  T "0", Str$(0): T "5", Str$(5): T "-5", Str$(-5): T "1.5", Str$(1.5): T "-1.5", Str$(-1.5): T "0.1", Str$(0.1)
  T "1E20", Str$(1E+20): T "1E-5", Str$(0.00001): T "Sng 0.1", Str$(CSng(0.1)): T "True", Str$(True): T "False", Str$(False)
  Y = 5: T "Byte", Str$(Y): I = -3: T "Int", Str$(I): L = 2147483647: T "Long", Str$(L): D = 1 / 3: T "1/3", Str$(D)
  Z = 0: Z = -Z: T "-0", Str$(Z): T "1E15", Str$(1E+15): T "1E16", Str$(1E+16): T "123456789012345", Str$(123456789012345#)
  T "max", Str$(1.79769313486231E+308): T "denorm", Str$(4.94065645841247E-324): T "str 12", Str$("12")
  F = 1E+20: T "Sng 1E20", Str$(F): F = 1 / 3: T "Sng 1/3", Str$(F): T "Str no $", Str(7)
  T "0.5", Str$(0.5): T "-0.5", Str$(-0.5): T "100", Str$(100#): T "1E-300", Str$(1E-300)
  S = "?": S = Str$("abc"): T "str abc", S
  S = "?": S = Str$(""): T "str empty", S
  S = "?": S = Str$("&H10"): T "str &H10", S
  S = "?": S = Str$(-1E-300): T "str -1e-300", S
  S = "?": S = Str$(123456789.123): T "str 123456789.123", S
  S = "?": S = Str$(1E+14 + 0.5): T "str 1E14+0.5", S
  S = "?": S = Str$(999999999999999#): T "str 15 nines", S
  S = "?": S = Str$(9999999999999999#): T "str 16 nines", S
  S = "?": S = Str$(0.1 + 0.2): T "str 0.1+0.2", S
  D = -0.001: T "-0.001", Str$(D): F = -0.25: T "Sng -0.25", Str$(F): B = True: T "B var", Str(B): T "B expr", Str(1 = 2)
  L = -2147483647 - 1: T "Long min", Str(L): T "mixed", "x" & Str$(3) & Str(-4) & "y"
  Console.WriteLine "Len " & Len(Str$(5)) & " " & Len(Str(-5))
End Sub
