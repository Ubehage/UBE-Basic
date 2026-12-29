'An error in an If or ElseIf condition leaves a procedure that has no handler and no Resume Next (VB6): no branch runs,
'nothing after the If runs, and in the caller the call's statement fails and its target keeps its value.
Option Explicit
Private Steps As Long

Private Function IfFails(ByVal N As Long) As Long
  IfFails = 1
  If ((1 \ N) > 0) Then Steps = (Steps + 1) Else Steps = (Steps + 2)
  Steps = (Steps + 4)
  IfFails = 2
End Function

Private Function ElseIfFails(ByVal N As Long) As Long
  ElseIfFails = 1
  If (N = 5) Then
    Steps = (Steps + 8)
  ElseIf ((1 \ N) > 0) Then
    Steps = (Steps + 16)
  Else
    Steps = (Steps + 32)
  End If
  Steps = (Steps + 64)
  ElseIfFails = 2
End Function

'100 when both errors left their procedures; one more bit for each thing that went otherwise.
Function Main() As Long
  Dim T As Long
  Dim U As Long
  Dim E1 As Long
  Dim E2 As Long
  Dim Bad As Long

  On Error Resume Next
  T = 3
  T = IfFails(0)
  E1 = Err.Number
  Err.Clear
  U = 3
  U = ElseIfFails(0)
  E2 = Err.Number
  If (Steps <> 0) Then Bad = (Bad Or 1)
  If (T <> 3) Then Bad = (Bad Or 2)
  If (U <> 3) Then Bad = (Bad Or 4)
  If (E1 <> 11) Then Bad = (Bad Or 8)
  If (E2 <> 11) Then Bad = (Bad Or 16)
  Main = (100 + Bad)
End Function
