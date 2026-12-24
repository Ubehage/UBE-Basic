'An error in a For header (its start, end or step) leaves a procedure that has no handler and no Resume Next (VB6): the
'body does not run, nothing after the loop runs, and in the caller the call's statement fails and its target keeps its
'value.
Option Explicit
Private Steps As Long

Private Function ForFails(ByVal Which As Long, ByVal N As Long) As Long
  Dim Index As Long

  ForFails = 1
  Select Case Which
    Case 1
      For Index = (1 \ N) To 3
        Steps = (Steps + 1)
      Next Index
    Case 2
      For Index = 1 To (1 \ N)
        Steps = (Steps + 1)
      Next Index
    Case 3
      For Index = 1 To 3 Step (1 \ N)
        Steps = (Steps + 1)
      Next Index
  End Select
  Steps = (Steps + 100)
  ForFails = 2
End Function

'100 when the three errors left the procedure; one more bit for each thing that went otherwise.
Function Main() As Long
  Dim T As Long
  Dim Which As Long
  Dim Bad As Long

  On Error Resume Next
  For Which = 1 To 3
    Err.Clear
    T = 3
    T = ForFails(Which, 0)
    If (T <> 3) Then Bad = (Bad Or 2)
    If (Err.Number <> 11) Then Bad = (Bad Or 4)
  Next Which
  If (Steps <> 0) Then Bad = (Bad Or 1)
  Main = (100 + Bad)
End Function
