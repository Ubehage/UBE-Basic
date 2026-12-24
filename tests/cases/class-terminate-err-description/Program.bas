Option Explicit

'Leaves Err at 1000 with a description of its own.
Sub Fail()
  Err.Raise 1000, , "outer text"
End Sub

'Ends an object whose Class_Terminate works with Err in the way Mode says, then shows the caller's Err.
Sub Try(ByVal Mode As Long)
  'Fail's error stays in Err for the rest (Resume Next: without it the error would leave Try, 0.0.300).
  On Error Resume Next
  Dim X As Class1
  Fail
  Set X = New Class1
  X.Mode = Mode
  Set X = Nothing
  Console.WriteLine "mode " & Mode & ": " & Err.Number & " " & Err.Description
End Sub

'Every mode once.
Sub Main()
  Dim Count As Long
  Console.Show
  For Count = 0 To 4
    Try Count
  Next Count
End Sub
