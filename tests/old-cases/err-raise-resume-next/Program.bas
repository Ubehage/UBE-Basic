Option Explicit

Private Sub Note(ByVal Text As String)
  Console.WriteLine Text
End Sub

Private Sub Plain()
  On Error Resume Next
  Err.Raise 5
  Note "plain after " & Err.Number
  Err.Raise 6, "Src", "Desc"
  Note "second " & Err.Number & " " & Err.Source & " " & Err.Description
End Sub

Private Sub Looped()
  Dim I As Long
  On Error Resume Next
  For I = 1 To 3
    Err.Raise 100 + I
    Note "loop " & I & " " & Err.Number
  Next I
End Sub

Private Sub Inner()
  On Error GoTo 0
  Err.Raise 7
  Note "inner not reached"
End Sub

Private Sub Outer()
  On Error Resume Next
  Inner
  Note "outer after " & Err.Number
End Sub

Private Sub InHandler()
  On Error GoTo H
  Err.Raise 8
  Note "inhandler not reached"
  Exit Sub
H:
  On Error Resume Next
  Err.Raise 9
  Note "inhandler after raise " & Err.Number
End Sub

Private Sub InHandlerReset()
  On Error GoTo H
  Err.Raise 8
  Exit Sub
H:
  On Error GoTo -1
  On Error Resume Next
  Err.Raise 9
  Note "reset after raise " & Err.Number
End Sub

Private Sub MinusOne()
  On Error Resume Next
  On Error GoTo -1
  Err.Raise 10
  Note "minusone after " & Err.Number
End Sub

Private Sub NotTaken(ByVal Flag As Boolean)
  If Flag Then On Error Resume Next
  Err.Raise 11
  Note "nottaken after " & Err.Number
End Sub

Private Function Give() As Long
  On Error Resume Next
  Err.Raise 12
  Give = 3
End Function

Private Sub Odd()
  On Error Resume Next
  Err.Raise 0
  Note "zero " & Err.Number
  Err.Raise 3000000000#
  Note "big " & Err.Number
End Sub

Private Sub OffAgain()
  On Error Resume Next
  On Error GoTo 0
  Err.Raise 13
  Note "offagain not reached"
End Sub

Sub Main()
  Dim X As Long
  Console.Show
  On Error Resume Next
  Plain
  Note "main 1 " & Err.Number
  Err.Clear
  Looped
  Outer
  Err.Clear
  InHandler
  Note "main after inhandler " & Err.Number
  Err.Clear
  InHandlerReset
  Note "main after reset " & Err.Number
  Err.Clear
  MinusOne
  Note "main after minusone " & Err.Number
  Err.Clear
  NotTaken False
  Note "main after nottaken false " & Err.Number
  Err.Clear
  NotTaken True
  Err.Clear
  X = Give()
  Note "give " & X & " " & Err.Number
  Err.Clear
  Odd
  Err.Clear
  OffAgain
  Note "main after offagain " & Err.Number
End Sub
