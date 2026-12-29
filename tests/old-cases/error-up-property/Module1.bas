Attribute VB_Name = "Module1"
'A Property Get and a Property Let that fail with no handler: the error leaves them and reaches Main's Resume Next.
Option Explicit

'100 when both errors left the properties; one more bit for each thing that went otherwise.
Function Main() As Long
  Dim C As New Counter
  Dim T As Long
  Dim E1 As Long
  Dim E2 As Long
  Dim Bad As Long

  On Error Resume Next
  C.Value = 7
  If ((Err.Number <> 11) Or (C.Stored <> 0)) Then Bad = (Bad Or 1)
  Err.Clear
  T = 3
  T = C.Value
  E1 = Err.Number
  Err.Clear
  C.Divisor = 1
  C.Value = 9
  E2 = Err.Number
  If (T <> 3) Then Bad = (Bad Or 2)
  If (E1 <> 11) Then Bad = (Bad Or 4)
  If ((E2 <> 0) Or (C.Stored <> 9)) Then Bad = (Bad Or 8)
  If (C.Steps <> 2) Then Bad = (Bad Or 16)
  Main = (100 + Bad)
End Function
