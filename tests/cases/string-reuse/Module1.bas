Attribute VB_Name = "Module1"
'Short Strings given back are used again: every String keeps its own characters while others of the same and
'other lengths are made, changed, shortened (Val) and freed around it; many short Strings in a row stay fast.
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

'Returns the text that slot Index holds in round Pass.
Private Function Expected(ByVal Index As Long, ByVal Pass As Long) As String
  Dim Length As Long

  Length = (((Index * 7) + (Pass * 13)) Mod 90)
  Expected = String$(Length, ChrW$(65 + ((Index + Pass) Mod 26))) & CStr(Index)
End Function

Sub Main()
  Dim Texts(0 To 199) As String
  Dim Index As Long
  Dim Pass As Long
  Dim Wrong As Long
  Dim Total As Double
  Dim Text As String
  Dim Number As Double
  Dim Ticks As Long

  Console.Show
  For Pass = 0 To 49
    For Index = 0 To 199
      If (((Index + Pass) Mod 3) <> 0) Then Texts(Index) = Expected(Index, Pass)
      If (((Index + Pass) Mod 5) = 0) Then Texts(Index) = ""
      Number = Val("  " & CStr(Index) & ".5 rest of the text")
      Total = (Total + Number)
    Next Index
    For Index = 0 To 199
      If (((Index + Pass) Mod 5) = 0) Then
        If (Len(Texts(Index)) <> 0) Then Wrong = (Wrong + 1)
      ElseIf (((Index + Pass) Mod 3) <> 0) Then
        If (Texts(Index) <> Expected(Index, Pass)) Then Wrong = (Wrong + 1)
      End If
    Next Index
  Next Pass
  Console.WriteLine "wrong: " & CStr(Wrong)
  Console.WriteLine "sum of Val: " & CStr(Total)
  Total = 0
  Ticks = GetTickCount()
  For Index = 1 To 3000000
    Text = Left$("abcdefgh", ((Index Mod 8) + 1)) & CStr((Index Mod 100))
    Total = (Total + Len(Text))
  Next Index
  Ticks = (GetTickCount() - Ticks)
  If (Ticks < 400) Then
    Console.WriteLine "short strings, fast: " & CStr(Total)
  Else
    Console.WriteLine "short strings, slow: " & CStr(Total) & " in " & CStr(Ticks) & " ms"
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
