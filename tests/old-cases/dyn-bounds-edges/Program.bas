'Dynamic arrays at both ends of LongLong: every index inside works, every one outside is error 9.
Private Fails As Long

Private Function Try(A() As Byte, ByVal Index As LongLong) As Long
  On Error GoTo Failed
  Try = A(Index)
  Exit Function
Failed:
  If (Err.Number = 9) Then Fails = Fails + 1
  Try = -1
End Function

Function Main() As Long
  Dim Top() As Byte, Low() As Byte, One() As Byte, Q As LongLong, M As LongLong, Sum As Long
  Q = 9223372036854775807
  M = -Q - 1
  ReDim Top(Q - 2 To Q)
  ReDim Low(M To M + 2)
  ReDim One(Q To Q)
  Top(Q) = 7: Top(Q - 2) = 1: Low(M) = 2: Low(M + 2) = 4: One(Q) = 8
  Sum = Try(Top, Q) + Try(Top, Q - 2) + Try(Low, M) + Try(Low, M + 2) + Try(One, Q)
  'Outside: just below and above, the other end of LongLong (whose distance wraps around 64 bits), 0.
  Call Try(Top, Q - 3): Call Try(Top, M): Call Try(Top, M + 2): Call Try(Top, 0)
  Call Try(Low, M + 3): Call Try(Low, Q): Call Try(Low, Q - 1): Call Try(Low, -1)
  Call Try(One, Q - 1): Call Try(One, M): Call Try(One, 0)
  Main = (Sum * 100) + Fails
End Function
