Attribute VB_Name = "Module1"
'Print # to a file, 300,000 lines (T41, 0.0.243): written through a buffer of 512 bytes, as VB6 does, not with one
'write of the system per statement.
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
  Dim I As Long
  Dim Ticks As Long
  Dim Size As LongLong
  Dim LineEnd As LongLong
  Console.Show
  Ticks = GetTickCount()
  Open "fast.txt" For Output As #1
  For I = 1 To 300000
    Print #1, "line of text"; I
  Next I
  Size = LOF(1)
  Close #1
  Ticks = (GetTickCount() - Ticks)
  'The size without the line ends, the same on every system (CR LF on Windows, LF on Linux).
  Open "line-end.txt" For Output As #2
  Print #2,
  LineEnd = LOF(2)
  Close #2
  Size = (Size - (300000 * LineEnd))
  If (Ticks < 600) Then
    Console.WriteLine "fast: " & CStr(Size)
  Else
    Console.WriteLine "slow: " & CStr(Size) & " in " & CStr(Ticks) & " ms"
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
