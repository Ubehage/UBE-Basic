Attribute VB_Name = "Program"
Option Explicit

'Array elements given ByRef stay cheap (0.0.288, review rev288e fault 2): a procedure of the program's own that
'swaps two elements of a local array, of a module's array and of an array parameter takes at most 8 ns a call, and a
'DLL that gets two elements of a local or a module's array at most 12 ns a call; the DLL given two elements of a
'module's array also at most 2 times what it takes given two Long variables. RtlMoveMemory with a length of 0 is the
'DLL; each DLL time is the best of five rounds. Prints "fast" for each, or the time it took. Measured 2026-12-21, ns a
'call, 12 runs (0.0.287: 6, its own compiler and library): Swap 2.1 to 2.4 for a local array, 2.0 to 2.4 for a
'module's, 2.0 to 2.1 for an array parameter (0.0.287 2.5 to 2.9, 6.9 to 7.3 and 2.5 to 2.7); the DLL 4.0 to 4.2 for a
'local array and for a module's (0.0.287 4.2 to 4.5 and 6.8 to 8.4), two Long variables 3.8 to 3.9, so 1.06 to 1.09
'times (0.0.287 1.70 to 2.07). A copy with one AddressOf added, so that each element of the module's array takes an
'atomic lock (as the reviewed 0.0.288 did in every program): the DLL 18.3 to 18.8 for the module's array, 5.2 to 5.3
'times the variables' time (5.2 to 5.4 for the local array, whose count is plain).

Private Declare Function QueryPerformanceCounter Lib "kernel32" (C As Currency) As Long
Private Declare Function QueryPerformanceFrequency Lib "kernel32" (C As Currency) As Long
Private Declare Sub MoveL Lib "kernel32" Alias "RtlMoveMemory" (Dst As Long, Src As Long, ByVal N As LongPtr)

Private M() As Long
Private X As Long
Private Y As Long
Private F As Currency
Private T0 As Currency
Private T1 As Currency

'Swaps two Longs.
Sub Swap(X As Long, Y As Long)
  Dim T As Long
  T = X
  X = Y
  Y = T
End Sub

'Returns the ns a call of Count calls between T0 and T1 took.
Function PerCall(ByVal Count As Long) As Double
  PerCall = (((T1 - T0) / F) * 1000000000# / Count)
End Function

'Shows whether a call took at most Limit ns.
Sub Report(ByVal Name As String, ByVal Ns As Double, ByVal Limit As Double)
  If (Ns <= Limit) Then
    Console.WriteLine Name & ": fast"
  Else
    Console.WriteLine Name & ": slow, " & Format$(Ns, "0.00") & " ns a call"
  End If
End Sub

'Swaps elements of an array parameter.
Sub Passed(B() As Long)
  Dim I As Long
  Call QueryPerformanceCounter(T0)
  For I = 1 To 20000000
    Swap B(I Mod 100), B((I + 7) Mod 100)
  Next I
  Call QueryPerformanceCounter(T1)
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
  ReDim A(0 To 99)
  ReDim M(0 To 99)
  Call QueryPerformanceFrequency(F)
  Call QueryPerformanceCounter(T0)
  For I = 1 To 20000000
    Swap A(I Mod 100), A((I + 7) Mod 100)
  Next I
  Call QueryPerformanceCounter(T1)
  Report "Swap, local array", PerCall(20000000), 8
  Call QueryPerformanceCounter(T0)
  For I = 1 To 20000000
    Swap M(I Mod 100), M((I + 7) Mod 100)
  Next I
  Call QueryPerformanceCounter(T1)
  Report "Swap, module's array", PerCall(20000000), 8
  Passed A
  For K = 1 To 5
    Call QueryPerformanceCounter(T0)
    For I = 1 To 2000000
      Call MoveL(A(I Mod 100), A((I + 7) Mod 100), 0)
    Next I
    Call QueryPerformanceCounter(T1)
    If (K = 1) Or (PerCall(2000000) < BestA) Then BestA = PerCall(2000000)
    Call QueryPerformanceCounter(T0)
    For I = 1 To 2000000
      Call MoveL(M(I Mod 100), M((I + 7) Mod 100), 0)
    Next I
    Call QueryPerformanceCounter(T1)
    If (K = 1) Or (PerCall(2000000) < BestM) Then BestM = PerCall(2000000)
    Call QueryPerformanceCounter(T0)
    For I = 1 To 2000000
      Call MoveL(X, Y, 0)
    Next I
    Call QueryPerformanceCounter(T1)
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
