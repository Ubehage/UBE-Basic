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
Sub Main()
  Console.Show
  Dim A() As Long, S() As String
  Dim I As Long, T As Long, Sum As Double
  T = GetTickCount()
  For I = 0 To 199999
    ReDim Preserve A(0 To I)
    A(I) = I
    ReDim Preserve S(0 To I)
    S(I) = "x"
  Next I
  For I = 0 To 199999
    Sum = Sum + A(I) + Len(S(I))
  Next I
  T = GetTickCount() - T
  If (T < 1500) Then Console.WriteLine "fast " & Sum Else Console.WriteLine "slow " & Sum & " " & T & " ms"
End Sub

#If Not Win64 Then
'Returns the milliseconds of the monotonic clock (clock_gettime, CLOCK_MONOTONIC), cut to a Long as GetTickCount's.
Private Function GetTickCount() As Long
  Dim T As TickSpec
  Call ClockGetTime(1, T)
  GetTickCount = CLng(((T.Seconds * 1000) + (T.Nanoseconds \ 1000000)) And &H7FFFFFFF)
End Function
#End If
