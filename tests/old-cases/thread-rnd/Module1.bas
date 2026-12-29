Attribute VB_Name = "Module1"
'Rnd on 8 threads at once (T43): one sequence for the whole program, as in VB6 (owner, 2026-12-18), so the
'threads together take its first 800,000 numbers, each exactly once, in some order. Their sum must be the sum of
'the same 800,000 numbers taken by the main thread alone from the same start (Rnd(-1)). Without the lock threads
'would take a number twice or lose one, and the sums would differ.
Option Explicit

Private Const THREADS As Long = 8
Private Const EACH_THREAD As Long = 100000

Private Sums(0 To 7) As LongLong
Private Counts(0 To 7) As Long

Public Function Work(ByVal Param As LongPtr) As LongPtr
  Dim Turn As Long
  Dim Value As Single

  For Turn = 1 To EACH_THREAD
    Value = Rnd()
    Sums(Param) = Sums(Param) + CLngLng(Value * 16777216)
    Counts(Param) = Counts(Param) + 1
  Next Turn
End Function

Function Main() As Long
  Dim Index As Long
  Dim Total As LongLong
  Dim Alone As LongLong
  Dim Count As Long

  Call Rnd(-1)
  If Not RunThreads(AddressOf Work, THREADS) Then
    Main = 1
    Exit Function
  End If
  For Index = 0 To (THREADS - 1)
    Total = Total + Sums(Index)
    Count = Count + Counts(Index)
  Next Index
  Call Rnd(-1)
  For Index = 1 To (THREADS * EACH_THREAD)
    Alone = Alone + CLngLng(Rnd() * 16777216)
  Next Index
  If (Count <> (THREADS * EACH_THREAD)) Then
    Main = 2
  ElseIf (Total <> Alone) Then
    Main = 3
  End If
End Function
