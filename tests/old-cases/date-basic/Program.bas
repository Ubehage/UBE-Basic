Option Explicit
'Date (T19.7a and b): literals, storing between Date and numbers, + - with numbers, Date - Date, the other
'operators' types, comparisons, parameters, ByRef, Function values, arrays, records, module variables, errors,
'and text (ISO on every PC, as the owner decided).
Type Rec
  B As Byte
  D As Date
End Type
Dim ModD As Date

Function NextDay(ByVal D As Date) As Date
  NextDay = D + 1
End Function

Sub Later(ByRef D As Date, ByVal Hours As Long)
  D = D + (Hours / 24)
End Sub

Sub Main()
  Console.Show
  Dim D As Date, E As Date, X As Double, L As Long, C As Currency, I As Integer, F As Single, B As Boolean
  Dim S As String
  Dim A(2) As Date
  Dim R As Rec
  D = #12/11/2026 2:30:05 PM#
  X = D: Console.WriteLine "D " & D & " X " & X
  X = #12/11/2026#: Console.WriteLine "date " & #12/11/2026# & " " & X
  X = #2:30:05 PM#: Console.WriteLine "time " & #2:30:05 PM# & " " & X
  X = #1/1/100#: Console.WriteLine "min " & #1/1/100# & " " & X
  X = #12/31/9999 11:59:59 PM#: Console.WriteLine "max " & #12/31/9999 11:59:59 PM# & " " & X
  X = #12/30/1899#: Console.WriteLine "zero " & #12/30/1899# & " " & X
  X = #12/29/1899 6:00:00 AM#: Console.WriteLine "before " & #12/29/1899 6:00:00 AM# & " " & X
  X = #2026-12-11 14:30:05#: Console.WriteLine "iso " & #2026-12-11 14:30:05# & " " & X
  X = #14:30#: Console.WriteLine "24h " & #14:30# & " " & X
  X = #2/29/2024#: Console.WriteLine "leap " & X
  Console.WriteLine "D+1 " & (D + 1) & " 1+D " & (1 + D) & " D+1.5 " & (D + 1.5) & " D-1 " & (D - 1) & " D-0.5 " & (D - 0.5)
  Console.WriteLine "D-D " & (D - #12/10/2026#) & " 1-D " & (1 - D) & " -D " & (-D)
  Console.WriteLine "D+D " & (#1/1/1900# + #1/2/1900#) & " D*2 " & (D * 2) & " D/2 " & (D / 2) & " D\2 " & (D \ 2) & " D Mod 7 " & (D Mod 7)
  Console.WriteLine "D+1@ " & (D + 1@) & " D+1! " & (D + 1!) & " D+True " & (D + True) & " Not D " & (Not D)
  Console.WriteLine "types " & ((D - D) + 0.5) & " " & ((#1/1/1900# + 0.5) - 1)
  Console.WriteLine "cmp " & (D > #12/10/2026#) & " " & (D = #12/11/2026 2:30:05 PM#) & " " & (D = 46367.604224537) & " " & (D = 46367.6042@) & " " & (#1/1/1900# = 2)
  L = D: C = D: F = D: B = D: I = #1/2/1900#
  Console.WriteLine "stored " & L & " " & C & " " & F & " " & B & " " & I
  E = 1.5: Console.WriteLine "E=1.5 " & E
  E = -1.5: Console.WriteLine "E=-1.5 " & E
  E = 2958465.99999: Console.WriteLine "E=2958465.99999 " & E
  E = 36526: Console.WriteLine "E=36526 " & E
  If D Then Console.WriteLine "If D True"
  E = 0
  If E Then Console.WriteLine "If 0 True" Else Console.WriteLine "If 0 False"
  Console.WriteLine "NextDay " & NextDay(D)
  E = D: Later E, 12: Console.WriteLine "Later " & E
  A(1) = D: A(2) = A(1) + 1: Console.WriteLine "array " & A(0) & " " & A(1) & " " & A(2)
  R.D = D: R.B = 7: Console.WriteLine "record " & R.D & " " & R.B & " Len " & Len(D) & " LenB " & LenB(R)
  ModD = D - 365: Console.WriteLine "module " & ModD
  S = D: Console.WriteLine "S=D " & S
  'Time rounded to the second when written, halves up; a carry moves to the next day.
  E = 0.99999: Console.WriteLine "0.99999 " & E
  E = 0.999995: Console.WriteLine "0.999995 " & E
  E = 46367.99999999: Console.WriteLine "46367.99999999 " & E
  E = -1.99999999: Console.WriteLine "-1.99999999 " & E
  E = 0.5 / 86400: Console.WriteLine "half second " & E
  E = 1.5 / 86400: Console.WriteLine "1.5 seconds " & E
  E = 2.5 / 86400: Console.WriteLine "2.5 seconds " & E
  E = -657434.99999999: Console.WriteLine "-657434.99999999 " & E
  'Errors: error 6 beyond the limits, also from arithmetic; the variable keeps its value.
  On Error Resume Next
  E = #1/1/2000#: Err.Clear: E = 2958466: Console.WriteLine "2958466 " & E & " err " & Err.Number
  E = #1/1/2000#: Err.Clear: E = -657435: Console.WriteLine "-657435 " & E & " err " & Err.Number
  E = #1/1/2000#: Err.Clear: E = -657434.9999999: Console.WriteLine "-657434.9999999 " & E & " err " & Err.Number
  E = #1/1/2000#: Err.Clear: E = 2958465.9999999: Console.WriteLine "2958465.9999999 " & E & " err " & Err.Number
  E = #1/1/2000#: Err.Clear: E = 1E+300: Console.WriteLine "1E300 " & E & " err " & Err.Number
  E = #1/1/2000#: Err.Clear: E = #12/31/9999# + 1: Console.WriteLine "max+1 " & E & " err " & Err.Number
  X = 7: Err.Clear: X = #12/31/9999# + 1: Console.WriteLine "X=max+1 " & X & " err " & Err.Number
  X = 7: Err.Clear: X = #1/1/100# - 1: Console.WriteLine "X=min-1 " & X & " err " & Err.Number
  X = 7: Err.Clear: X = -#12/31/9999#: Console.WriteLine "X=-max " & X & " err " & Err.Number
  X = 7: Err.Clear: X = #12/31/9999# - #1/1/100#: Console.WriteLine "X=max-min " & X & " err " & Err.Number
  I = 7: Err.Clear: I = #1/1/2000#: Console.WriteLine "I=2000 " & I & " err " & Err.Number
End Sub
