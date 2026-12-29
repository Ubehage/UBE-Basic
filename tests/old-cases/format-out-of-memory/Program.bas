Option Explicit

'With the memory full, Format fails the statement with error 7 and leaves S as it was, and what it keeps between
'calls (the PC's settings, the last format read) is right again once memory is back (T38). Main gives 100000,
'plus a bit for each check that does not hold: 1 the first Format (it reads the PC's settings), 2 to 1024 a
'number format, a date format, a text format, Currency, Yes/No, a Date and a number without a format, an
'exponent, Long Date, text read as a number; 2048 a result that differs once memory is back, 4096 and 8192 a
'format that is ignored once memory is back; 16384 to 8388608 (2 ^ (13 + each format's number)) a format that,
'with a little memory left so it fails part of the way, gives anything but its right text or error 7.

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

'Gives the memory back.
Private Sub FreeMemory()
  On Error Resume Next
  Dim Index As Long

  For Index = 0 To (Count - 1)
    Parts(Index) = ""
  Next Index
  Count = 0
End Sub

'Gives back the last Pieces Strings FillMemory made (the smallest), so a little memory is free.
Private Sub FreeLast(ByVal Pieces As Long)
  On Error Resume Next
  Do While ((Pieces > 0) And (Count > 0))
    Count = (Count - 1)
    Parts(Count) = ""
    Pieces = (Pieces - 1)
  Loop
End Sub

'True when the statement before failed with error 7 and left S as it was; clears Err.
Private Function Failed() As Boolean
  Failed = ((Err.Number = 7) And (S = "kept"))
  Err.Clear
End Function

'Returns each of the formats checked, by number (1 to 10). Its error goes up to the caller.
Private Function Formatted(ByVal Which As Long, ByVal Both As Date) As String
  On Error GoTo Failing
  Select Case Which
    Case 1
      Formatted = Format(12345.678, "#,##0.00")
    Case 2
      Formatted = Format(Both, "yyyy-mm-dd hh:nn:ss ddd mmm AM/PM")
    Case 3
      Formatted = Format("abc", ">@@@@")
    Case 4
      Formatted = Format(1234.5, "Currency")
    Case 5
      Formatted = Format(True, "Yes/No")
    Case 6
      Formatted = Format(Both)
    Case 7
      Formatted = Format(0.00000015, "0.00E+00")
    Case 8
      Formatted = Format(12.5)
    Case 9
      Formatted = Format(Both, "Long Date")
    Case Else
      Formatted = Format("1234", "0.0")
  End Select
  Exit Function
Failing:
  Err.Raise Err.Number
End Function

Function Main() As Long
  On Error Resume Next
  Dim Bad As Long
  Dim Both As Date
  Dim Expected(1 To 10) As String
  Dim Which As Long
  Dim Room As Long

  Both = DateSerial(2026, 12, 17) + TimeSerial(14, 30, 5)
  S = "kept"
  FillMemory
  S = Format(5, "000")
  If Not Failed() Then Bad = (Bad Or 1)
  FreeMemory
  For Which = 1 To 10
    Expected(Which) = Formatted(Which, Both)
  Next Which
  For Which = 1 To 10
    FillMemory
    S = Formatted(Which, Both)
    If Not Failed() Then Bad = (Bad Or (2 ^ Which))
  Next Which
  FreeMemory
  For Which = 10 To 1 Step -1
    If (Formatted(Which, Both) <> Expected(Which)) Then Bad = (Bad Or 2048)
  Next Which
  If (Format(5, "000") <> "005") Then Bad = (Bad Or 4096)
  If (Format(Both, "yyyy") <> "2026") Then Bad = (Bad Or 8192)
  For Which = 1 To 10
    For Room = 1 To 24
      FreeMemory
      S = "kept"
      FillMemory
      FreeLast Room
      S = Formatted(Which, Both)
      If (Err.Number = 0) Then
        If (S <> Expected(Which)) Then Bad = (Bad Or (2 ^ (13 + Which)))
      ElseIf Not Failed() Then
        Bad = (Bad Or (2 ^ (13 + Which)))
      End If
      Err.Clear
    Next Room
  Next Which
  Main = (100000 + Bad)
End Function
