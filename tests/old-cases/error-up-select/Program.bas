'An error in a Select Case value or in a Case item leaves a procedure that has no handler and no Resume Next (VB6): no
'Case runs, nothing after the Select runs, and in the caller the call's statement fails and its target keeps its value.
Option Explicit
Private Steps As Long

Private Function ValueFails(ByVal N As Long) As Long
  ValueFails = 1
  Select Case (1 \ N)
    Case 1
      Steps = (Steps + 1)
    Case Else
      Steps = (Steps + 2)
  End Select
  Steps = (Steps + 4)
  ValueFails = 2
End Function

Private Function ItemFails(ByVal N As Long) As Long
  ItemFails = 1
  Select Case N
    Case 5
      Steps = (Steps + 8)
    Case (1 \ N), 0
      Steps = (Steps + 16)
    Case Else
      Steps = (Steps + 32)
  End Select
  Steps = (Steps + 64)
  ItemFails = 2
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
  T = ValueFails(0)
  E1 = Err.Number
  Err.Clear
  U = 3
  U = ItemFails(0)
  E2 = Err.Number
  If (Steps <> 0) Then Bad = (Bad Or 1)
  If (T <> 3) Then Bad = (Bad Or 2)
  If (U <> 3) Then Bad = (Bad Or 4)
  If (E1 <> 11) Then Bad = (Bad Or 8)
  If (E2 <> 11) Then Bad = (Bad Or 16)
  Main = (100 + Bad)
End Function
