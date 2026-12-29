Attribute VB_Name = "Module1"
'Stores into the elements of arrays Variants hold, timed: 3,000,000 stores of a Long into a Long() and of a
'Long into a Variant(), and as many reads back (VB6 265 to 281 ms, UBE 0.0.176 281 ms; measured 2026-12-14).
Option Explicit

#If Win64 Then
Private Declare Function GetTickCount Lib "kernel32" () As Long
#Else
'Linux: the milliseconds of the monotonic clock, as GetTickCount gives them on Windows (GetTickCount at the end).
Private Type TickSpec
  Seconds As LongLong
  Nanoseconds As LongLong
End Type
Private Declare Function ClockGetTime Lib "libc.so.6" Alias "clock_gettime" (ByVal Clock As Long, T As TickSpec) As Long
#End If

Sub Main()
  Dim V As Variant
  Dim W As Variant
  Dim A(1023) As Long
  Dim X(1023) As Variant
  Dim I As Long
  Dim Check As Long
  Dim Ticks As Long

  Console.Show
  V = A
  W = X
  Ticks = GetTickCount()
  For I = 1 To 3000000
    V(I And 1023) = I
    W(I And 1023) = I
    Check = ((Check + V((I + 7) And 1023) + W((I + 3) And 1023)) And 1048575)
  Next I
  Ticks = (GetTickCount() - Ticks)
  If (Ticks < 450) Then
    Console.WriteLine "fast: " & CStr(Check)
  Else
    Console.WriteLine "slow: " & CStr(Check) & " in " & CStr(Ticks) & " ms"
  End If
End Sub

#If Not Win64 Then
'Returns the milliseconds of the monotonic clock (clock_gettime, CLOCK_MONOTONIC), cut to a Long as GetTickCount's.
Private Function GetTickCount() As Long
  Dim T As TickSpec
  Call ClockGetTime(1, T)
  GetTickCount = CLng(((T.Seconds * 1000) + (T.Nanoseconds \ 1000000)) And &H7FFFFFFF)
End Function
#End If
