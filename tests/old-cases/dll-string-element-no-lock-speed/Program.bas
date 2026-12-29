Attribute VB_Name = "Program"
Option Explicit

'String elements of a module's array given ByRef to a DLL cost about what String variables do, in a program without
'AddressOf (0.0.288): no code of the program can run until the DLL returns, so the array takes no lock, as for a Long
'element. Each call gives the DLL four elements (or four variables), null Strings, so that what a lock costs is not
'hidden by copying texts; the DLL is GetCurrentThreadId, which reads none of its arguments (Windows x64: the caller
'gives and takes them). The best of nine rounds of a million calls each; prints "fast" when the elements take at most
'1.7 times the variables' time. Measured 2026-12-21, 20 runs each: this program 1.16 to 1.21 (about 24.5 ns a call
'against 21); a copy with one AddressOf added, so that each element takes its atomic lock as the reviewed 0.0.288 did,
'2.45 to 2.48 (about 51 ns). With 24 such programs running at once on the PC's 32 processors: 0.94 to 1.41 and 1.40 to
'2.92 (the case runs alone, with the speed tests).

Private Declare Function QueryPerformanceCounter Lib "kernel32" (C As Currency) As Long
Private Declare Function Nop4 Lib "kernel32" Alias "GetCurrentThreadId" (A As String, B As String, C As String, D As String) As Long

Private D() As String
Private G1 As String
Private G2 As String
Private G3 As String
Private G4 As String

Sub Main()
  Dim I As Long
  Dim K As Long
  Dim T0 As Currency
  Dim T1 As Currency
  Dim BestE As Currency
  Dim BestV As Currency
  Console.Show
  ReDim D(0 To 99)
  For K = 1 To 9
    Call QueryPerformanceCounter(T0)
    For I = 1 To 1000000
      Call Nop4(D(I Mod 100), D((I + 1) Mod 100), D((I + 2) Mod 100), D((I + 3) Mod 100))
    Next I
    Call QueryPerformanceCounter(T1)
    If (K = 1) Or ((T1 - T0) < BestE) Then BestE = (T1 - T0)
    Call QueryPerformanceCounter(T0)
    For I = 1 To 1000000
      Call Nop4(G1, G2, G3, G4)
    Next I
    Call QueryPerformanceCounter(T1)
    If (K = 1) Or ((T1 - T0) < BestV) Then BestV = (T1 - T0)
  Next K
  If (BestE <= (BestV * 1.7)) Then
    Console.WriteLine "fast"
  Else
    Console.WriteLine "slow: the elements take " & CStr(Int((BestE / BestV) * 100) / 100) & " times the variables' time"
  End If
  Console.WriteLine "[" & D(5) & "] [" & G1 & "] " & CStr(StrPtr(D(5))) & " " & CStr(StrPtr(G1))
End Sub
