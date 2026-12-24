Attribute VB_Name = "Module1"
'A class's method that fails with no handler: the error leaves it and reaches Main's Resume Next, called directly and
'through a With block.
Option Explicit

'100 when the errors left the method; one more bit for each thing that went otherwise.
Function Main() As Long
  Dim W As New Worker
  Dim T As Long
  Dim Bad As Long

  On Error Resume Next
  T = 3
  T = W.Work(0)
  If ((T <> 3) Or (Err.Number <> 11)) Then Bad = (Bad Or 1)
  Err.Clear
  With W
    T = 4
    T = .Work(1)
    If ((T <> 4) Or (Err.Number <> 1234)) Then Bad = (Bad Or 2)
  End With
  If (Err.Description <> "Inner failed") Then Bad = (Bad Or 4)
  If (W.Steps <> 0) Then Bad = (Bad Or 8)
  Main = (100 + Bad)
End Function
