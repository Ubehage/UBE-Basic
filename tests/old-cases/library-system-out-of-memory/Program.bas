Option Explicit

'With the memory full, Environ, Command and Open fail with error 7 (Out of memory) and leave S as it was;
'before 0.0.218 Environ and Command crashed on Windows (the text was copied to address 0). Main gives 100000,
'plus a bit for each check that does not fail as it should (1 Environ by name, 2 by number, 4 Command, 8 Open).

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
  Dim Name As String
  Dim Path As String

  Name = "PATH"
  Path = "memory-test.txt"
  S = "kept"
  FillMemory
  S = Environ(Name)
  If Not Failed() Then Bad = (Bad Or 1)
  FillMemory
  S = Environ(1)
  If Not Failed() Then Bad = (Bad Or 2)
  FillMemory
  S = Command$()
  If Not Failed() Then Bad = (Bad Or 4)
  FillMemory
  Open Path For Output As #1
  If (Err.Number <> 7) Then Bad = (Bad Or 8)
  Err.Clear
  Main = (100000 + Bad)
End Function
