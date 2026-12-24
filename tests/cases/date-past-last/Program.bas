Option Explicit
'A Date For counter may step past the last date (VB6 the same); its text, parts, DateAdd and DateDiff are then
'error 5, Date arithmetic that stays outside error 6 (VB6, measured 2026-12-11).

Sub R(ByVal L As String)
  Console.WriteLine L & ": err" & Str$(Err.Number)
  Err.Clear
End Sub

Sub T(ByVal D As Date, ByVal P As String)
  On Error Resume Next
  Dim X As Double
  Dim I As Integer
  Dim L As LongLong
  Dim S As String
  X = CDbl(D): R P & "CDbl" & Str$(X)
  S = "": S = CStr(D): R P & "CStr [" & S & "]"
  S = "": S = D & "": R P & "& [" & S & "]"
  I = -1: I = Year(D): R P & "Year" & Str$(I)
  I = -1: I = Month(D): R P & "Month" & Str$(I)
  I = -1: I = Day(D): R P & "Day" & Str$(I)
  I = -1: I = Hour(D): R P & "Hour" & Str$(I)
  I = -1: I = Minute(D): R P & "Minute" & Str$(I)
  I = -1: I = Second(D): R P & "Second" & Str$(I)
  I = -1: I = Weekday(D): R P & "Weekday" & Str$(I)
  I = -1: I = DatePart("d", D): R P & "DatePart d" & Str$(I)
  I = -1: I = DatePart("h", D): R P & "DatePart h" & Str$(I)
  L = -1: L = DateDiff("d", #1/1/2000#, D): R P & "DateDiff d" & Str$(L)
  L = -1: L = DateDiff("yyyy", D, #1/1/2000#): R P & "DateDiff yyyy" & Str$(L)
  X = -1: X = DateAdd("h", 0, D): R P & "DateAdd h 0" & Str$(X)
  X = -1: X = DateAdd("m", 0, D): R P & "DateAdd m 0" & Str$(X)
  X = -1: X = D + 0: R P & "+ 0" & Str$(X)
  X = -1: X = Int(D): R P & "Int" & Str$(X)
  X = -1: X = Fix(D): R P & "Fix" & Str$(X)
  X = -1: X = Abs(D): R P & "Abs" & Str$(X)
  X = -1: X = Round(D): R P & "Round" & Str$(X)
  X = -1: X = Round(#1/1/2000#, -1): R P & "Round -1" & Str$(X)
  I = -1: If D > #1/1/2000# Then I = 1 Else I = 0
  R P & ">" & Str$(I)
End Sub

Sub Main()
  On Error Resume Next
  Console.Show
  Dim D As Date
  Dim N As Long
  For D = #12/30/9999# To #12/31/9999#
    N = N + 1
  Next D
  Console.WriteLine "up: count" & Str$(N) & "," & Str$(CDbl(D))
  T D, "up "
  N = 0
  For D = #1/2/100# To #1/1/100# Step -1
    N = N + 1
  Next D
  Console.WriteLine "down: count" & Str$(N) & "," & Str$(CDbl(D))
  T D, "down "
  N = 0
  For D = #12/31/9999# To #12/31/9999 11:00:00 PM# Step #6:00:00 AM#
    N = N + 1
  Next D
  Console.WriteLine "hours: count" & Str$(N) & "," & Str$(CDbl(D))
  N = 0
  D = #1/1/2000#
  For D = 1 To 3000000 Step 1000000
    N = N + 1
  Next D
  R "To outside: count" & Str$(N) & "," & Str$(CDbl(D))
  N = 0
  D = #1/1/2000#
  For D = #1/1/2026# To 3000000 Step 1500000
    N = N + 1
  Next D
  R "To outside 2: count" & Str$(N) & "," & Str$(CDbl(D))
End Sub
