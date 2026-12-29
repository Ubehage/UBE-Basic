'Fills the memory, then makes a String no handler is ready for: error 7 leaves Main and ends the program with its
'message, written while the memory is still full.
Option Explicit
Private Parts(0 To 99999) As String
Private Count As Long

'Takes all the memory there is, in Strings of 1 MB, then smaller, down to one character (the C style: each failure
'is read in Err).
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

Function Main() As Long
  Dim T As String

  FillMemory
  FillMemory
  T = String$(100000, "q")
  Main = 5
End Function
