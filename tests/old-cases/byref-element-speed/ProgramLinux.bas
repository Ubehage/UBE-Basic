Attribute VB_Name = "Program"
Option Explicit

'Array elements given ByRef stay cheap (0.0.288, review rev288e fault 2), the Linux version: a procedure of the
'program's own that swaps two elements of a local array, of a module's array and of an array parameter takes at most
'8 ns a call, and a DLL that gets two elements of a local or a module's array at most 12 ns a call, as on Windows.
'The limits are multiplied by UBE_TESTS_FACTOR when tests/run-tests.sh gives one (-t, for a slower machine such as a
'VM). As that leaves room for a lock, the DLL given two elements of a module's array may also take at most 2 times
'what it takes given two Long variables (a ratio, the same on a slower machine). libc's memmove with a length of 0 is
'the DLL, clock_gettime (CLOCK_MONOTONIC) the clock; each DLL time is the best of five rounds. Prints "fast" for each,
'or the time it took. Measured 2026-12-21 in the Mint VM, ns a call, 8 runs with -t 2's factor (the VM runs some
'programs 1.5 to 2 times slower than others): Swap 2.1 to 3.4; the DLL 5.5 to 10.6 for a local array, 5.8 to 11.0 for
'a module's, 1.08 to 1.14 times what it takes with two variables. A copy with one AddressOf added, so that each element
'of the module's array takes an atomic lock (as the reviewed 0.0.288 did in every program): 20.2 to 29.6 for the
'module's array, which passed the limit of 12 times 2 in 7 of 8 runs, and 3.65 to 3.70 times the variables' time.

Private Type Timespec
  Sec As LongLong
  NSec As LongLong
End Type

Private Declare Function ClockGetTime Lib "libc.so.6" Alias "clock_gettime" (ByVal Clock As Long, T As Timespec) As Long
Private Declare Function MoveL Lib "libc.so.6" Alias "memmove" (Dst As Long, Src As Long, ByVal N As LongPtr) As LongPtr

Private Const CLOCK_MONOTONIC As Long = 1

Private M() As Long
Private X As Long
Private Y As Long
Private T0 As Timespec
Private T1 As Timespec
Private Factor As Double

'Swaps two Longs.
Sub Swap(X As Long, Y As Long)
  Dim T As Long
  T = X
  X = Y
  Y = T
End Sub

'Returns the ns a call of Count calls between T0 and T1 took.
Function PerCall(ByVal Count As Long) As Double
  PerCall = ((((T1.Sec - T0.Sec) * 1000000000#) + (T1.NSec - T0.NSec)) / Count)
End Function

'Shows whether a call took at most Limit ns (times the factor).
Sub Report(ByVal Name As String, ByVal Ns As Double, ByVal Limit As Double)
  If (Ns <= (Limit * Factor)) Then
    Console.WriteLine Name & ": fast"
  Else
    Console.WriteLine Name & ": slow, " & Format$(Ns, "0.00") & " ns a call"
  End If
End Sub

'Swaps elements of an array parameter.
Sub Passed(B() As Long)
  Dim I As Long
  Call ClockGetTime(CLOCK_MONOTONIC, T0)
  For I = 1 To 20000000
    Swap B(I Mod 100), B((I + 7) Mod 100)
  Next I
  Call ClockGetTime(CLOCK_MONOTONIC, T1)
  Report "Swap, array parameter", PerCall(20000000), 8
End Sub

Sub Main()
  Dim I As Long
  Dim K As Long
  Dim A() As Long
  Dim BestA As Double
  Dim BestM As Double
  Dim BestV As Double
  Console.Show
  Factor = Val(Environ$("UBE_TESTS_FACTOR"))
  If (Factor < 1) Then Factor = 1
  ReDim A(0 To 99)
  ReDim M(0 To 99)
  Call ClockGetTime(CLOCK_MONOTONIC, T0)
  For I = 1 To 20000000
    Swap A(I Mod 100), A((I + 7) Mod 100)
  Next I
  Call ClockGetTime(CLOCK_MONOTONIC, T1)
  Report "Swap, local array", PerCall(20000000), 8
  Call ClockGetTime(CLOCK_MONOTONIC, T0)
  For I = 1 To 20000000
    Swap M(I Mod 100), M((I + 7) Mod 100)
  Next I
  Call ClockGetTime(CLOCK_MONOTONIC, T1)
  Report "Swap, module's array", PerCall(20000000), 8
  Passed A
  For K = 1 To 5
    Call ClockGetTime(CLOCK_MONOTONIC, T0)
    For I = 1 To 2000000
      Call MoveL(A(I Mod 100), A((I + 7) Mod 100), 0)
    Next I
    Call ClockGetTime(CLOCK_MONOTONIC, T1)
    If (K = 1) Or (PerCall(2000000) < BestA) Then BestA = PerCall(2000000)
    Call ClockGetTime(CLOCK_MONOTONIC, T0)
    For I = 1 To 2000000
      Call MoveL(M(I Mod 100), M((I + 7) Mod 100), 0)
    Next I
    Call ClockGetTime(CLOCK_MONOTONIC, T1)
    If (K = 1) Or (PerCall(2000000) < BestM) Then BestM = PerCall(2000000)
    Call ClockGetTime(CLOCK_MONOTONIC, T0)
    For I = 1 To 2000000
      Call MoveL(X, Y, 0)
    Next I
    Call ClockGetTime(CLOCK_MONOTONIC, T1)
    If (K = 1) Or (PerCall(2000000) < BestV) Then BestV = PerCall(2000000)
  Next K
  Report "DLL, local array", BestA, 12
  Report "DLL, module's array", BestM, 12
  If (BestM <= (BestV * 2)) Then
    Console.WriteLine "DLL, module's array against variables: fast"
  Else
    Console.WriteLine "DLL, module's array against variables: slow, " & Format$(BestM / BestV, "0.00") & " times"
  End If
End Sub
