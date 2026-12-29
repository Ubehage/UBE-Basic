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
'LCase$ and UCase$ of plain text (letters of both cases, digits, signs) 200,000 times each: fast, and right.
Sub Main()
  Dim I As Long
  Dim Text As String
  Dim Lower As String
  Dim Upper As String
  Dim Total As Long
  Dim T As Long
  Console.Show
  Text = "The Quick Brown Fox jumps over 13 lazy Dogs {at} [noon] ~ Zz_"
  T = GetTickCount()
  For I = 1 To 200000
    Lower = LCase$(Text)
    Upper = UCase$(Text)
    Total = Total + AscW(Mid$(Lower, (I Mod 60) + 1, 1)) + AscW(Mid$(Upper, (I Mod 60) + 1, 1))
  Next I
  T = (GetTickCount() - T)
  Console.WriteLine Lower
  Console.WriteLine Upper
  If (T < 200) Then Console.WriteLine "fast " & CStr(Total) Else Console.WriteLine "slow " & CStr(Total) & " " & T & " ms"
End Sub

#If Not Win64 Then
'Returns the milliseconds of the monotonic clock (clock_gettime, CLOCK_MONOTONIC), cut to a Long as GetTickCount's.
Private Function GetTickCount() As Long
  Dim T As TickSpec
  Call ClockGetTime(1, T)
  GetTickCount = CLng(((T.Seconds * 1000) + (T.Nanoseconds \ 1000000)) And &H7FFFFFFF)
End Function
#End If
