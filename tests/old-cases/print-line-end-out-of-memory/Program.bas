Option Explicit

'With the memory nearly full, each Print # of a short word writes the word and its line end, or fails with error 7
'and writes nothing (T38). Main gives 100000, plus a bit for each check that does not hold: 1 a Print # that gave
'another error, 2 a file that holds anything but one line "w" for each Print # that did not fail.

Private Parts(0 To 99999) As String
Private Count As Long
Private Word As String

'Fills the memory with Strings, halving their size until not even one character fits.
Private Sub FillMemory()
  'Each failing String$ is taken here (Resume Next; since 0.0.300 the error would leave FillMemory).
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

'Prints Word to #1: returns 0 when it did, else the error its statement failed with.
Private Function PrintError() As Long
  On Error GoTo Failing
  Print #1, Word
  Exit Function
Failing:
  PrintError = Err.Number
End Function

Function Main() As Long
  On Error Resume Next
  Dim Bad As Long
  Dim Room As Long
  Dim Problem As Long
  Dim Printed As Long
  Dim Line As String
  Dim Size As Long
  Dim Lines As Long
  Dim Done As Long

  Open "f1.txt" For Output As #1
  For Size = 1 To 12
    Word = String$(Size, "w")
    For Room = 1 To 24
      FreeMemory
      FillMemory
      FreeLast Room
      Problem = PrintError()
      If (Problem = 0) Then
        Printed = (Printed + Size)
        Done = (Done + 1)
      ElseIf (Problem <> 7) Then
        Bad = (Bad Or 1)
      End If
    Next Room
  Next Size
  FreeMemory
  Close #1
  Open "f1.txt" For Input As #2
  Do While Not EOF(2)
    Line Input #2, Line
    If (Line <> String$(Len(Line), "w")) Then Bad = (Bad Or 2)
    If ((Len(Line) < 1) Or (Len(Line) > 12)) Then Bad = (Bad Or 2)
    Printed = (Printed - Len(Line))
    Lines = (Lines + 1)
  Loop
  Close #2
  If (Printed <> 0) Then Bad = (Bad Or 2)
  If (Lines <> Done) Then Bad = (Bad Or 2)
  Main = (100000 + Bad)
End Function
