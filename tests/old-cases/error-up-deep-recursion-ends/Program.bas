'Recursion with no end and no handler: the frame that no longer fits the stack gives error 28, which leaves every level
'and then Main, and ends the program with its message (VB6).
Option Explicit
Private Depth As Long

Private Function Deep(ByVal S As String) As Long
  Depth = (Depth + 1)
  Deep = (Deep(Left$(S & "x", 5)) + 1)
  Depth = (Depth - 1)
End Function

Function Main() As Long
  Dim R As Long

  R = Deep("")
  Main = 5
End Function
