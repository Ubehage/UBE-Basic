'Errors 5 and 6 stay in Err across calls of library routines that succeed (their On Error Resume Next comes after a
'Const or a Static line): 56.
Function Main() As Long
  Dim A As Long
  Dim B As Long
  Dim E1 As Long
  Dim E2 As Long

  On Error Resume Next
  Err.Raise 5
  A = TwiceConst(3)
  E1 = Err.Number
  Err.Raise 6
  B = PlusCalls(3)
  E2 = Err.Number
  If ((A <> 6) Or (B <> 4)) Then E1 = 9
  Main = ((E1 * 10) + E2)
End Function
