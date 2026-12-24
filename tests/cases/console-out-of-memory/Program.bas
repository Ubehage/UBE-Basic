Option Explicit

'With the memory full, the Console's statements fail with error 7 instead of losing their error (T38): the first
'line end (which the library reads from the system once), a key and a line read from standard input (input.txt:
'"xyz", "next"). What fails is gone (the key, the line); what comes after it is read as it should be. Main gives
'100000, plus a bit for each check that does not hold: 1 WriteLine's first line end, 2 a line written once
'memory is back, 4 ReadKey, 8 the next key, 16 ReadLine, 32 the next line, 64 Color with a wrong number (5).

Private Parts(0 To 99999) As String
Private S As String
Private Count As Long

'Fills the memory with Strings, halving their size until not even one character fits.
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

'True when Console.WriteLine "" fails with error 7: its statement goes to the handler (an error left in Err while
'the statement goes on does not count).
Private Function WriteLineFails() As Boolean
  On Error GoTo Failing
  Console.WriteLine ""
  Exit Function
Failing:
  WriteLineFails = (Err.Number = 7)
End Function

'True when the statement before failed with error 7 and left S as it was; clears Err.
Private Function Failed() As Boolean
  Failed = ((Err.Number = 7) And (S = "kept"))
  Err.Clear
End Function

Function Main() As Long
  On Error Resume Next
  Dim Bad As Long

  Console.Show
  S = "kept"
  FillMemory
  If Not WriteLineFails() Then Bad = (Bad Or 1)
  Err.Clear
  FreeMemory
  Console.WriteLine "back"
  If (Err.Number <> 0) Then Bad = (Bad Or 2)
  Err.Clear
  FillMemory
  S = Console.ReadKey
  If Not Failed() Then Bad = (Bad Or 4)
  FreeMemory
  S = Console.ReadKey
  If (S <> "y") Then Bad = (Bad Or 8)
  S = "kept"
  Err.Clear
  FillMemory
  S = Console.ReadLine
  If Not Failed() Then Bad = (Bad Or 16)
  FreeMemory
  S = Console.ReadLine
  If (S <> "next") Then Bad = (Bad Or 32)
  Err.Clear
  Console.Color 99
  If (Err.Number <> 5) Then Bad = (Bad Or 64)
  Main = (100000 + Bad)
End Function
