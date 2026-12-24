' Date constants, For with Date counters and steps, Select Case on Dates and Optional Date parameters;
' every value as VB6 gives it (measured 2026-12-11), the text in ISO.
Option Explicit
Const C1 As Date = #12/11/2026#
Const C2 = #1/2/2030 10:00:00 AM#
Const C3 As Date = 46367.5
Const C4 = C1 + 1
Const C5 = C1 - C1
Const C6 As Double = #12/11/2026 6:00:00 AM#
Const C7 As Long = #12/11/2026 6:00:00 PM#
Const C8 = -C1
Const C9 = C1 * 2
Const C10 As Date = 1

Sub W(ByVal L As String, ByVal T As String, ByVal X As Double)
  On Error Resume Next
  Console.WriteLine L & ": " & T & " |" & Str$(X)
End Sub

Sub P1(Optional ByVal D As Date = #1/2/2000#)
  On Error Resume Next
  W "P1", "" & D, D
End Sub
Sub P2(Optional ByVal D As Date)
  On Error Resume Next
  W "P2", "" & D, D
End Sub
Sub P3(Optional ByVal D As Date = 36526.25)
  On Error Resume Next
  W "P3", "" & D, D
End Sub
Sub P4(Optional D As Date = #1/1/2000 6:00:00 PM#)
  On Error Resume Next
  W "P4", "" & D, D
End Sub

Sub S(ByVal D As Date)
  On Error Resume Next
  Select Case D
    Case #12/11/2026#: Console.WriteLine "S " & D & ": exact"
    Case #1/1/2026# To #12/31/2026#: Console.WriteLine "S " & D & ": in 2026"
    Case Is > #1/1/2030#: Console.WriteLine "S " & D & ": after 2030"
    Case 46000: Console.WriteLine "S " & D & ": number 46000"
    Case 46001.5: Console.WriteLine "S " & D & ": number 46001.5"
    Case Else: Console.WriteLine "S " & D & ": else"
  End Select
End Sub

Sub SN(ByVal N As Double)
  On Error Resume Next
  Select Case N
    Case #12/11/2026#: Console.WriteLine "SN " & N & ": date"
    Case #1/1/2026# To #12/31/2026#: Console.WriteLine "SN " & N & ": range"
    Case Else: Console.WriteLine "SN " & N & ": else"
  End Select
End Sub

Sub Main()
  On Error Resume Next
  Console.Show
  Dim D As Date
  Dim N As Long
  Dim X As Double
  Dim L As Long
  W "C1", "" & C1, C1
  W "C2", "" & C2, C2
  W "C3", "" & C3, C3
  W "C4", "" & C4, C4
  W "C5", "" & C5, C5
  W "C6", "" & C6, C6
  W "C7", "" & C7, C7
  W "C8", "" & C8, C8
  W "C9", "" & C9, C9
  W "C10", "" & C10, C10
  N = 0
  For D = #1/1/2026# To #1/5/2026#
    N = N + 1
  Next D
  W "For1 count " & N, "" & D, D
  N = 0
  For D = #1/1/2026# To #1/2/2026# Step 0.25
    N = N + 1
  Next D
  W "For2 count " & N, "" & D, D
  N = 0
  For D = #1/1/2026# To #1/2/2026# Step 1 / 24
    N = N + 1
  Next D
  W "For3 count " & N, "" & D, D
  N = 0
  For D = #1/1/2026# To #1/2/2026# Step #6:00:00 AM#
    N = N + 1
  Next D
  W "For4 count " & N, "" & D, D
  N = 0
  For D = #1/5/2026# To #1/1/2026# Step -1
    N = N + 1
  Next D
  W "For5 count " & N, "" & D, D
  N = 0
  For L = #1/1/2026# To #1/3/2026 6:00:00 PM#
    N = N + 1
  Next L
  W "For6 count " & N, "" & L, L
  N = 0
  For X = #1/1/2026# To #1/2/2026# Step #12:00:00 PM#
    N = N + 1
  Next X
  W "For7 count " & N, "" & X, X
  N = 0
  For D = #12/30/9999# To #12/31/9999#
    N = N + 1
  Next D
  W "For8 count " & N & " err" & Str$(Err.Number), "" & D, D
  Err.Clear
  N = 0
  For D = 1 To 3
    N = N + 1
  Next D
  W "For9 count " & N, "" & D, D
  S #12/11/2026#
  S #6/1/2026#
  S #12/31/2026 6:00:00 AM#
  S #1/2/2030#
  S 46000
  S 46001.5
  S #1/1/2025#
  S #1/1/1990#
  SN 46367
  SN 46100
  SN 1
  P1
  P1 #3/4/2005#
  P2
  P3
  P4
  P2 #3/4/2005 1:00:00 AM#
End Sub
