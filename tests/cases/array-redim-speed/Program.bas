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
Function Small(ByVal N As Long) As Long
  Dim A() As Integer
  ReDim A(0 To N) As Integer
  A(N) = 1
  Small = A(N)
End Function
Sub Main()
  Console.Show
  Dim I As Long, S As Long, T As Long
  T = GetTickCount()
  For I = 1 To 1000000
    S = S + Small(12)
  Next I
  T = GetTickCount() - T
  If (T < 1500) Then Console.WriteLine "fast " & S Else Console.WriteLine "slow " & S & " " & T & " ms"
End Sub

#If Not Win64 Then
'Returns the milliseconds of the monotonic clock (clock_gettime, CLOCK_MONOTONIC), cut to a Long as GetTickCount's.
Private Function GetTickCount() As Long
  Dim T As TickSpec
  Call ClockGetTime(1, T)
  GetTickCount = CLng(((T.Seconds * 1000) + (T.Nanoseconds \ 1000000)) And &H7FFFFFFF)
End Function
#End If
