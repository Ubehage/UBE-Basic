Attribute VB_Name = "Module1"
'Sin, Cos and Tan (T41): the bits of every result over 300,000 inputs each (small, large, negative, near the
'multiples of pi/2, up to 1E+18), as a hash that must stay what it was before they were made faster, then a speed
'part: 1,000,000 Sin and Cos each.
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

Private Hash As LongLong

Private Sub Mix(ByVal R As Double)
  Hash = (((Hash * 31) + (PeekLongLong(VarPtr(R)) And 268435455)) And 17592186044415)
End Sub

Private Function Angle(ByVal I As Long) As Double
  Select Case (I Mod 6)
    Case 0
      Angle = I * 0.37
    Case 1
      Angle = -I * 1.7
    Case 2
      Angle = I * 1E-06
    Case 3
      Angle = I * 12345678.9
    Case 4
      Angle = I * 1.5707963267948966
    Case Else
      Angle = I * 3.1E+12
  End Select
End Function

Sub Main()
  Dim I As Long
  Dim Ticks As Long
  Dim Total As Double

  Console.Show
  For I = 1 To 300000
    Mix Sin(Angle(I))
  Next I
  Console.WriteLine "sin " & CStr(Hash)
  Hash = 0
  For I = 1 To 300000
    Mix Cos(Angle(I))
  Next I
  Console.WriteLine "cos " & CStr(Hash)
  Hash = 0
  For I = 1 To 300000
    Mix Tan(Angle(I))
  Next I
  Console.WriteLine "tan " & CStr(Hash)
  Ticks = GetTickCount()
  For I = 1 To 1000000
    Total = Total + Sin(I) + Cos(I)
  Next I
  Ticks = (GetTickCount() - Ticks)
  If (Ticks < 600) Then
    Console.WriteLine "fast: " & CStr(CLng(Total * 1000))
  Else
    Console.WriteLine "slow: " & CStr(CLng(Total * 1000)) & " in " & CStr(Ticks) & " ms"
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
