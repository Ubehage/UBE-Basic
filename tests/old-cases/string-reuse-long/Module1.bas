Attribute VB_Name = "Module1"
'Strings of 64 characters and more given back are kept and used again: every String keeps its own characters
'while others from 1 to 3000 characters are made, grown, shortened in place (Val) and freed around it; a String
'grown one character at a time to 2000, many times over, stays fast.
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

  Length = (((Index * 37) + (Pass * 101)) Mod 3000)
  Expected = String$(Length, ChrW$(65 + ((Index + Pass) Mod 26))) & CStr(Index)
End Function

Sub Main()
  Dim Texts(0 To 99) As String
  Dim Index As Long
  Dim Pass As Long
  Dim Wrong As Long
  Dim Total As Double
  Dim Text As String
  Dim Ticks As Long

  Console.Show
  For Pass = 0 To 29
    For Index = 0 To 99
      If (((Index + Pass) Mod 3) <> 0) Then Texts(Index) = Expected(Index, Pass)
      If (((Index + Pass) Mod 7) = 0) Then Texts(Index) = Texts(Index) & String$(((Index * 13) Mod 200), "x")
      If (((Index + Pass) Mod 5) = 0) Then Texts(Index) = ""
      Total = (Total + Val(String$(((Index * 31) Mod 150), " ") & CStr(Index) & ".25 and more text"))
    Next Index
    For Index = 0 To 99
      If (((Index + Pass) Mod 5) = 0) Then
        If (Len(Texts(Index)) <> 0) Then Wrong = (Wrong + 1)
      ElseIf (((Index + Pass) Mod 3) <> 0) Then
        Text = Expected(Index, Pass)
        If (((Index + Pass) Mod 7) = 0) Then Text = Text & String$(((Index * 13) Mod 200), "x")
        If (Texts(Index) <> Text) Then Wrong = (Wrong + 1)
      End If
    Next Index
  Next Pass
  Console.WriteLine "wrong: " & CStr(Wrong)
  Console.WriteLine "sum of Val: " & CStr(Total)
  Total = 0
  Ticks = GetTickCount()
  For Pass = 1 To 1000
    Text = ""
    For Index = 1 To 2000
      Text = Text & "x"
    Next Index
    Total = (Total + Len(Text))
  Next Pass
  Ticks = (GetTickCount() - Ticks)
  If (Ticks < 200) Then
    Console.WriteLine "grown, fast: " & CStr(Total)
  Else
    Console.WriteLine "grown, slow: " & CStr(Total) & " in " & CStr(Ticks) & " ms"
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
