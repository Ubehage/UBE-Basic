'An error in a loop's test leaves a procedure that has no handler and no Resume Next (VB6): the body does not run again,
'nothing after the loop runs, and in the caller the call's statement fails and its target keeps its value. A test at
'the bottom fails after the body ran once.
Option Explicit
Private Steps As Long

Private Function LoopFails(ByVal Which As Long, ByVal N As Long) As Long
  LoopFails = 1
  Select Case Which
    Case 1
      Do While ((1 \ N) > 0)
        Steps = (Steps + 1)
        If (Steps > 50) Then Exit Do
      Loop
    Case 2
      Do
        Steps = (Steps + 1000)
        If (Steps > 5000) Then Exit Do
      Loop Until ((1 \ N) > 0)
    Case 3
      While ((1 \ N) > 0)
        Steps = (Steps + 1)
        If (Steps > 50) Then N = 1
      Wend
  End Select
  Steps = (Steps + 100)
  LoopFails = 2
End Function

'100 when the three errors left the procedure (the bottom test's body ran once); one more bit for each thing that
'went otherwise.
Function Main() As Long
  Dim T As Long
  Dim Which As Long
  Dim Bad As Long

  On Error Resume Next
  For Which = 1 To 3
    Err.Clear
    T = 3
    T = LoopFails(Which, 0)
    If (T <> 3) Then Bad = (Bad Or 2)
    If (Err.Number <> 11) Then Bad = (Bad Or 4)
  Next Which
  If (Steps <> 1000) Then Bad = (Bad Or 1)
  Main = (100 + Bad)
End Function
