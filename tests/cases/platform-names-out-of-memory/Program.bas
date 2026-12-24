Option Explicit

'MonthName, WeekdayName and Weekday with the system's first day of the week, with the memory nearly full. Each call
'gives its whole result or fails with error 7 and keeps its target (T38). Main gives 100000, plus a bit for each
'kind of call that gave a wrong result once (1 for the first kind, 2 the next, 4 the third), and 8 when MonthName(3)
'is not "marts" at the end (Danish regional settings, as the other cases: the locale was lost). The program's first
'locale call is made with the memory nearly full.

Private Parts(0 To 199999) As String
Private Count As Long
Private Const FIRST_KIND As Long = 1
Private Const LAST_KIND As Long = 3
Private Const ROOMS As Long = 24

'Fills the memory with Strings, halving their size until not even one character fits.
Private Sub FillMemory()
  'Each failing String$ is taken here (Resume Next; since 0.0.300 the error would leave FillMemory).
  On Error Resume Next
  Dim Size As Long

  Size = 1048576
  Do While ((Size > 0) And (Count < 199999))
    Parts(Count) = String$(Size, "a")
    If (Err.Number = 0) Then
      Count = (Count + 1)
    Else
      Err.Clear
      Size = (Size \ 2)
    End If
  Loop
End Sub

'Gives the memory back.
Private Sub FreeMemory()
  On Error Resume Next
  Dim Index As Long

  For Index = 0 To (Count - 1)
    Parts(Index) = ""
  Next Index
  Count = 0
End Sub

'Gives back the last Strings FillMemory made (the smallest) until at least Characters characters are free. By
'size, not by count: on Linux the fills leave the memory in pieces, and the last Strings get very small.
Private Sub FreeLast(ByVal Characters As Long)
  On Error Resume Next
  Do While ((Characters > 0) And (Count > 0))
    Count = (Count - 1)
    Characters = (Characters - Len(Parts(Count)))
    Parts(Count) = ""
  Loop
End Sub

'Makes the result of call Kind in Result: returns 0 when it did, else the error its statement failed with.
Private Function Attempt(ByVal Kind As Long, ByRef Result As String) As Long
  On Error GoTo Failing
  Select Case Kind
    Case 1
      Result = MonthName(3)
    Case 2
      Result = WeekdayName(2, True)
    Case 3
      Result = CStr(Weekday(DateSerial(2026, 12, 17), 0))
    Case 4
      Result = Format(1234.5, "Currency")
    Case 5
      Result = Format(DateSerial(2026, 12, 17), "Long Date")
    Case 6
      Result = Environ$("UBE_CASE_NONE") & "|" & CStr(Len(Environ$(1)) > 0)
    Case 7
      Result = Command$()
    Case 8
      Result = "opened"
      Open "nofolder/x.txt" For Input As #2
    Case 9
      Open "in.txt" For Input As #3
      Line Input #3, Result
      Close #3
  End Select
  Exit Function
Failing:
  Attempt = Err.Number
End Function

Function Main() As Long
  On Error Resume Next
  Dim Results(1 To 9, 1 To 24) As String
  Dim Problems(1 To 9, 1 To 24) As Long
  Dim Room As Long
  Dim Kind As Long
  Dim Expected As String
  Dim Bad As Long
  Dim Text As String

  Open "in.txt" For Output As #1
  Print #1, "first line"
  Close #1
  For Room = 1 To ROOMS
    For Kind = FIRST_KIND To LAST_KIND
      FreeMemory
      Text = "kept"
      FillMemory
      FreeLast Int(1.6 ^ Room)
      Problems(Kind, Room) = Attempt(Kind, Text)
      'The memory back first: copying Text with the memory full could fail itself.
      FreeMemory
      Results(Kind, Room) = Text
      Close
    Next Kind
  Next Room
  For Kind = FIRST_KIND To LAST_KIND
    Text = ""
    If (Kind = 8) Then
      'It must fail with 76 (path not found).
      Expected = "76 opened"
    Else
      Call Attempt(Kind, Text)
      Expected = "0 " & Text
    End If
    Close
    For Room = 1 To ROOMS
      If (Problems(Kind, Room) = 7) Then
        'A clean error 7 keeps the target; kind 8 sets "opened" before its Open.
        If Not ((Results(Kind, Room) = "kept") Or ((Kind = 8) And (Results(Kind, Room) = "opened"))) Then Bad = (Bad Or (2 ^ (Kind - FIRST_KIND)))
      ElseIf ((CStr(Problems(Kind, Room)) & " " & Results(Kind, Room)) <> Expected) Then
        Bad = (Bad Or (2 ^ (Kind - FIRST_KIND)))
      End If
    Next Room
  Next Kind
  If (MonthName(3) <> "marts") Then Bad = (Bad Or 8)
  Main = (100000 + Bad)
End Function
