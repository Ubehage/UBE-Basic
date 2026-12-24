'An error four calls down leaves every procedure on the way (none has a handler or Resume Next) and reaches Main's
'handler with its number and text (VB6).
Option Explicit
Private Steps As Long

Private Function Level4(ByVal N As Long) As Long
  Level4 = (1 \ N)
  Steps = (Steps + 1)
End Function

Private Function Level3(ByVal N As Long) As Long
  Level3 = (Level4(N) + 1)
  Steps = (Steps + 2)
End Function

Private Sub Level2(ByVal N As Long)
  Dim T As Long

  T = Level3(N)
  Steps = (Steps + 4)
End Sub

Private Function Level1(ByVal N As Long) As String
  Level1 = "start"
  Level2 N
  Steps = (Steps + 8)
  Level1 = "end"
End Function

'100 when the error reached the handler from four levels down; one more bit for each thing that went otherwise.
Function Main() As Long
  Dim S As String
  Dim Bad As Long

  On Error GoTo Caught
  S = "kept"
  S = Level1(0)
  Main = 99
  Exit Function
Caught:
  If (Err.Number <> 11) Then Bad = (Bad Or 1)
  If (Err.Description <> "Division by zero") Then Bad = (Bad Or 2)
  If (S <> "kept") Then Bad = (Bad Or 4)
  If (Steps <> 0) Then Bad = (Bad Or 8)
  Main = (100 + Bad)
End Function
