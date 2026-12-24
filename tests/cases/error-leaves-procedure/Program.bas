'An error with no handler leaves the procedure; the caller's On Error Resume Next goes on after the call (VB6).
Private Steps As Long

Private Function Work() As Long
  Dim Z As Long
  Steps = 1
  Work = 7
  Work = 1 \ Z
  Steps = 2
End Function

Function Main() As Long
  Dim R As Long
  On Error Resume Next
  R = 3
  R = Work()
  Main = (Steps * 100) + (R * 10) + Err.Number
End Function
