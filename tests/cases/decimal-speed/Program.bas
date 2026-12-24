'Decimal + * / and - in Variants, timed: 400,000 rounds of all four (0.0.272).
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
  Dim A As Variant
  Dim B As Variant
  Dim C As Variant
  Dim Sum As Variant
  Dim I As Long
  Dim Ticks As Long

  Console.Show
  A = CDec("1234.5678")
  B = CDec("3")
  Sum = CDec(0)
  Ticks = GetTickCount()
  For I = 1 To 400000
    C = A + B
    C = C * B
    C = C / B
    C = C - A
    Sum = Sum + C
  Next I
  Ticks = (GetTickCount() - Ticks)
  If (Ticks < 400) Then
    Console.WriteLine "fast: " & CStr(Sum) & " " & CStr(VarType(Sum))
  Else
    Console.WriteLine "slow: " & CStr(Sum) & " " & CStr(VarType(Sum)) & " in " & CStr(Ticks) & " ms"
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
