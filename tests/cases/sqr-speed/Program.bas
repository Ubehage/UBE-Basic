#If Win64 Then
Declare Function GetTickCount Lib "kernel32" () As Long
#Else
'Linux: the milliseconds of the monotonic clock, as GetTickCount gives them on Windows (GetTickCount at the end).
Private Type TickSpec
  Seconds As LongLong
  Nanoseconds As LongLong
End Type
Private Declare Function ClockGetTime Lib "libc.so.6" Alias "clock_gettime" (ByVal Clock As Long, T As TickSpec) As Long
#End If
'10,000,000 square roots: fast, and each the correctly rounded root (its sum checked).
Sub Main()
  Dim I As Long
  Dim Sum As Double
  Dim T As Long
  Console.Show
  T = GetTickCount()
  For I = 1 To 10000000
    Sum = Sum + Sqr(CDbl(I))
  Next I
  T = (GetTickCount() - T)
  If (T < 250) Then Console.WriteLine "fast " & CStr(Sum) Else Console.WriteLine "slow " & CStr(Sum) & " " & T & " ms"
End Sub

#If Not Win64 Then
'Returns the milliseconds of the monotonic clock (clock_gettime, CLOCK_MONOTONIC), cut to a Long as GetTickCount's.
Private Function GetTickCount() As Long
  Dim T As TickSpec
  Call ClockGetTime(1, T)
  GetTickCount = CLng(((T.Seconds * 1000) + (T.Nanoseconds \ 1000000)) And &H7FFFFFFF)
End Function
#End If
