Private Declare Sub CopyByRef Lib "kernel32" Alias "RtlMoveMemory" (ByRef Target As Long128, ByRef Source As Long128, ByVal Length As LongPtr)
Private Declare Sub CopyByVal Lib "kernel32" Alias "RtlMoveMemory" (ByRef Target As Long128, ByVal Source As Long128, ByVal Length As LongPtr)

Function Main() As Long
  Dim A As Long128
  Dim B As Long128
  Dim R As Long

  A = -170141183460469231731687303715884105727
  CopyByRef B, A, 16
  If (B = A) Then R = (R + 1)
  B = 0
  CopyByVal B, (A + 1), 16
  If (B = -170141183460469231731687303715884105726) Then R = (R + 2)
  If (A = -170141183460469231731687303715884105727) Then R = (R + 4)
  Main = R
End Function
