Option Explicit

'With the memory full or nearly full, the file statements fail with error 7 or do their whole work, never part of
'it (T38). Main gives 100000, plus a bit for each check that does not hold: 1 a Print # that gave another error, 2
'a file that holds anything but one whole line for each Print # that did not fail, 4 an Open that did not fail
'with the memory full, 8 the number still open after it, 16 a Line Input # that gave another error, 32 one that
'gave a wrong line.

Private Parts(0 To 99999) As String
Private S As String
Private Count As Long
Private Word As String

'Fills the memory with Strings, halving their size until not even one character fits.
Private Sub FillMemory()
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

'Prints Word and a number to #1: returns 0 when it did, else the error its statement failed with.
Private Function PrintError(ByVal Number As Long) As Long
  On Error GoTo Failing
  Print #1, Word; Number
  Exit Function
Failing:
  PrintError = Err.Number
End Function

'Opens o3.txt as #3: returns 0 when it did, else the error its statement failed with.
Private Function OpenError() As Long
  On Error GoTo Failing
  Open "o3.txt" For Output As #3
  Exit Function
Failing:
  OpenError = Err.Number
End Function

'Reads a line of #2 into S: returns 0 when it did, else the error its statement failed with.
Private Function LineError() As Long
  On Error GoTo Failing
  Line Input #2, S
  Exit Function
Failing:
  LineError = Err.Number
End Function

Function Main() As Long
  On Error Resume Next
  Dim Bad As Long
  Dim Room As Long
  Dim Problem As Long
  Dim Printed(1 To 24) As Boolean
  Dim Line As String
  Dim Number As Long

  Word = "word"
  Open "f1.txt" For Output As #1
  For Room = 1 To 24
    FreeMemory
    FillMemory
    FreeLast Room
    Problem = PrintError(Room)
    If (Problem = 0) Then
      Printed(Room) = True
    ElseIf (Problem <> 7) Then
      Bad = (Bad Or 1)
    End If
  Next Room
  FreeMemory
  Close #1
  'One whole line for each Print # that did not fail, in order.
  Open "f1.txt" For Input As #2
  For Room = 1 To 24
    If Printed(Room) Then
      If EOF(2) Then
        Bad = (Bad Or 2)
      Else
        Line Input #2, Line
        If (Line <> ("word " & CStr(Room) & " ")) Then Bad = (Bad Or 2)
      End If
    End If
  Next Room
  If Not EOF(2) Then Bad = (Bad Or 2)
  Close #2
  FillMemory
  If (OpenError() <> 7) Then Bad = (Bad Or 4)
  FreeMemory
  Err.Clear
  Print #3, "x"
  If (Err.Number <> 52) Then Bad = (Bad Or 8)
  Err.Clear
  'Each Line Input # gives its line or fails with 7; a line it failed on is gone.
  Open "f2.txt" For Output As #2
  For Number = 1 To 24
    Print #2, "line " & CStr(Number)
  Next Number
  Close #2
  Open "f2.txt" For Input As #2
  For Number = 1 To 24
    FreeMemory
    S = "kept"
    FillMemory
    FreeLast Number
    Problem = LineError()
    If (Problem = 0) Then
      If (S <> ("line " & CStr(Number))) Then Bad = (Bad Or 32)
    ElseIf ((Problem <> 7) Or (S <> "kept")) Then
      Bad = (Bad Or 16)
    End If
  Next Number
  FreeMemory
  Close
  Main = (100000 + Bad)
End Function
