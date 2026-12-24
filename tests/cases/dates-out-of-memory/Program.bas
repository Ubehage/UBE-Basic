Option Explicit

'With the memory full, the date functions whose error 7 (Out of memory) the library lost before 0.0.223 fail
'the statement and leave S as it was (T38). Main gives 100000, plus a bit for each check that does not fail as
'it should: 1 Date$, 2 Time$, 4 the text of a Date with a time, 8 of a Date alone, 16 of a time alone, 32
'MonthName, 64 WeekdayName.

Private Parts(0 To 99999) As String
Private S As String
Private Count As Long

'Fills the memory with Strings, halving their size until not even one character fits (again before each
'check: what a failed one gave back would let the next succeed).
Private Sub FillMemory()
  'Each String that does not fit fails its statement (error 7), which this loop reads to go on smaller.
  On Error Resume Next
  Dim Size As Long

  Size = 1048576
  Do While ((Size > 0) And (Count < 99999))
    Parts(Count) = String$(Size, "a")
    If (Err.Number = 0) Then
      Count = (Count + 1)
    Else
      Err.Clear
      Size = (Size \ 2)
    End If
  Loop
End Sub

'True when the statement before failed with error 7 and left S as it was; clears Err.
Private Function Failed() As Boolean
  Failed = ((Err.Number = 7) And (S = "kept"))
  Err.Clear
End Function

Function Main() As Long
  On Error Resume Next
  Dim Bad As Long
  Dim Both As Date
  Dim OnlyDay As Date
  Dim Clock As Date
  Dim M As Long

  Both = DateSerial(2026, 12, 17) + TimeSerial(14, 30, 5)
  OnlyDay = DateSerial(2026, 12, 17)
  Clock = TimeSerial(14, 30, 5)
  M = 12
  S = "kept"
  FillMemory
  S = Date$
  If Not Failed() Then Bad = (Bad Or 1)
  FillMemory
  S = Time$
  If Not Failed() Then Bad = (Bad Or 2)
  FillMemory
  S = CStr(Both)
  If Not Failed() Then Bad = (Bad Or 4)
  FillMemory
  S = CStr(OnlyDay)
  If Not Failed() Then Bad = (Bad Or 8)
  FillMemory
  S = CStr(Clock)
  If Not Failed() Then Bad = (Bad Or 16)
  FillMemory
  S = MonthName(M)
  If Not Failed() Then Bad = (Bad Or 32)
  FillMemory
  S = WeekdayName(M \ 4)
  If Not Failed() Then Bad = (Bad Or 64)
  Main = (100000 + Bad)
End Function
