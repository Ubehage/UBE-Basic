Attribute VB_Name = "Module1"
'InStr's search for the first character (T41): every place of a find in Texts of 0 to 40 characters, from every
'start, a first character that is found often before the whole find is, characters from &H8000 up and
'surrogates, then a speed part: 2,000,000 finds over 200 characters.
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
  Dim Length As Long
  Dim Place As Long
  Dim Start As Long
  Dim Text As String
  Dim Check As Long
  Dim Line As String
  Dim Big As String
  Dim I As Long
  Dim Ticks As Long

  Console.Show
  'A "q" at each place of a Text of dots: the sum of the places found from every start.
  For Length = 0 To 40
    Check = 0
    For Place = 1 To Length
      Text = String$(Length, ".")
      Mid$(Text, Place, 1) = "q"
      For Start = 1 To (Length + 1)
        Check = (Check + (InStr(Start, Text, "q") * Start))
      Next Start
    Next Place
    Line = Line & " " & CStr(Check)
  Next Length
  Console.WriteLine "one:" & Line
  'A find whose first character comes often: "aab" in a's.
  Line = ""
  For Length = 0 To 40
    Text = String$(Length, "a") & "b" & String$(3, "a")
    Line = Line & " " & CStr(InStr(Text, "aab")) & "/" & CStr(InStr(3, Text, "ab")) & "/" & CStr(InStr(Text, "aaa" & "b"))
  Next Length
  Console.WriteLine "repeated:" & Line
  'Characters from &H8000 up, and a surrogate pair.
  Text = String$(20, ChrW(&H8000)) & ChrW(&HFFFF) & String$(9, ChrW(&H7FFF)) & ChrW(&HD83D) & ChrW(&HDE00) & "x"
  Console.WriteLine "high: " & CStr(InStr(Text, ChrW(&HFFFF))) & " " & CStr(InStr(Text, ChrW(&H7FFF))) & " " & CStr(InStr(Text, ChrW(&HD83D) & ChrW(&HDE00))) & " " & CStr(InStr(Text, ChrW(&HDE00))) & " " & CStr(InStr(Text, ChrW(&HFF))) & " " & CStr(InStr(Text, ChrW(&H80))) & " " & CStr(InStr(22, Text, ChrW(&H8000)))
  'Not found, and the ends.
  Console.WriteLine "ends: " & CStr(InStr("abc", "d")) & " " & CStr(InStr("abc", "c")) & " " & CStr(InStr("abc", "abcd")) & " " & CStr(InStr(3, "abc", "c")) & " " & CStr(InStr(4, "abc", "c")) & " " & CStr(InStr("", "a")) & " " & CStr(InStr("abc", "")) & " " & CStr(InStr(String$(17, "z") & "y", "y"))

  Big = String$(195, "e") & "needle"
  Check = 0
  Ticks = GetTickCount()
  For I = 1 To 2000000
    Check = (Check + InStr(Big, "need"))
  Next I
  Ticks = (GetTickCount() - Ticks)
  If (Ticks < 250) Then
    Console.WriteLine "fast: " & CStr(Check)
  Else
    Console.WriteLine "slow: " & CStr(Check) & " in " & CStr(Ticks) & " ms"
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
