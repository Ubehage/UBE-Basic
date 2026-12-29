'An error inside a With block on an array's element leaves a procedure that has no handler (VB6): the rest of the With
'does not run, and the array is no longer locked afterwards, so a ReDim of it works (error 10 otherwise).
Option Explicit
Private Type Entry
  A As Long
  S As String
End Type
Private Entries() As Entry
Private Steps As Long

Private Sub Fails(ByVal N As Long)
  With Entries(1)
    .S = "set"
    .A = (1 \ N)
    Steps = (Steps + 1)
  End With
  Steps = (Steps + 2)
End Sub

'Fails two levels down, inside With blocks on the elements of both levels.
Private Sub Outer(ByVal N As Long)
  With Entries(2)
    .A = 5
    Fails N
    .A = 6
  End With
End Sub

'100 when the errors left Fails and Outer and the ReDims worked; one more bit for each thing that went otherwise.
Function Main() As Long
  Dim Bad As Long

  ReDim Entries(1 To 2)
  On Error Resume Next
  Fails 0
  If (Err.Number <> 11) Then Bad = (Bad Or 1)
  Err.Clear
  ReDim Entries(1 To 3)
  If ((Err.Number <> 0) Or (UBound(Entries) <> 3)) Then Bad = (Bad Or 2)
  Err.Clear
  Outer 0
  If ((Err.Number <> 11) Or (Entries(2).A <> 5) Or (Entries(1).S <> "set")) Then Bad = (Bad Or 4)
  Err.Clear
  ReDim Preserve Entries(1 To 4)
  If ((Err.Number <> 0) Or (UBound(Entries) <> 4) Or (Entries(2).A <> 5)) Then Bad = (Bad Or 8)
  If (Steps <> 0) Then Bad = (Bad Or 16)
  Main = (100 + Bad)
End Function
