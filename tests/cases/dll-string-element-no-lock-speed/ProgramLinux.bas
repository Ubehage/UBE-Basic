Attribute VB_Name = "Program"
Option Explicit

'String elements of a module's array given ByRef to a DLL cost about what String variables do, in a program without
'AddressOf (0.0.288), the Linux version: no code of the program can run until the DLL returns, so the array takes no
'lock, as for a Long element. Each call gives the DLL four elements (or four variables), null Strings, so that what a
'lock costs is not hidden by copying texts; the DLL is libc's labs, which reads only its first argument as a number
'(System V: the caller gives and takes them), clock_gettime (CLOCK_MONOTONIC) the clock. The best of nine rounds of a
'million calls each; prints "fast" when the elements take at most 1.7 times the variables' time (a ratio, so the same
'on a slower machine). Measured 2026-12-21 in the Mint VM, 10 runs each: this program 1.05 to 1.09 (about 23 ns a call
'against 22); a copy with one AddressOf added, so that each element takes its atomic lock as the reviewed 0.0.288 did,
'2.47 to 2.53 (about 54 ns).

Private Type Timespec
  Sec As LongLong
  NSec As LongLong
End Type

Private Declare Function ClockGetTime Lib "libc.so.6" Alias "clock_gettime" (ByVal Clock As Long, T As Timespec) As Long
Private Declare Function Nop4 Lib "libc.so.6" Alias "labs" (A As String, B As String, C As String, D As String) As LongPtr

Private Const CLOCK_MONOTONIC As Long = 1

Private D() As String
Private G1 As String
Private G2 As String
Private G3 As String
Private G4 As String

'Returns the nanoseconds from T0 to T1.
Function Between(T0 As Timespec, T1 As Timespec) As Double
  Between = (((T1.Sec - T0.Sec) * 1000000000#) + (T1.NSec - T0.NSec))
End Function

Sub Main()
  Dim I As Long
  Dim K As Long
  Dim T0 As Timespec
  Dim T1 As Timespec
  Dim BestE As Double
  Dim BestV As Double
  Console.Show
  ReDim D(0 To 99)
  For K = 1 To 9
    Call ClockGetTime(CLOCK_MONOTONIC, T0)
    For I = 1 To 1000000
      Call Nop4(D(I Mod 100), D((I + 1) Mod 100), D((I + 2) Mod 100), D((I + 3) Mod 100))
    Next I
    Call ClockGetTime(CLOCK_MONOTONIC, T1)
    If (K = 1) Or (Between(T0, T1) < BestE) Then BestE = Between(T0, T1)
    Call ClockGetTime(CLOCK_MONOTONIC, T0)
    For I = 1 To 1000000
      Call Nop4(G1, G2, G3, G4)
    Next I
    Call ClockGetTime(CLOCK_MONOTONIC, T1)
    If (K = 1) Or (Between(T0, T1) < BestV) Then BestV = Between(T0, T1)
  Next K
  If (BestE <= (BestV * 1.7)) Then
    Console.WriteLine "fast"
  Else
    Console.WriteLine "slow: the elements take " & CStr(Int((BestE / BestV) * 100) / 100) & " times the variables' time"
  End If
  Console.WriteLine "[" & D(5) & "] [" & G1 & "] " & CStr(StrPtr(D(5))) & " " & CStr(StrPtr(G1))
End Sub
