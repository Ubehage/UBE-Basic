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
  Dim S As String
  Dim I As Long
  Dim T As Long
  Console.Show
  S = String$(128, "a")
  T = GetTickCount()
  For I = 1 To 20000000
    Mid$(S, ((I And 127) + 1), 1) = ChrW$(65 + (I And 15))
  Next I
  T = (GetTickCount() - T)
  If (T < 500) Then Console.WriteLine "fast " & Left$(S, 20) Else Console.WriteLine "slow " & Left$(S, 20) & " " & T & " ms"
End Sub

#If Not Win64 Then
'Returns the milliseconds of the monotonic clock (clock_gettime, CLOCK_MONOTONIC), cut to a Long as GetTickCount's.
Private Function GetTickCount() As Long
  Dim T As TickSpec
  Call ClockGetTime(1, T)
  GetTickCount = CLng(((T.Seconds * 1000) + (T.Nanoseconds \ 1000000)) And &H7FFFFFFF)
End Function
#End If
