Type Under
  V(1 To 16383) As Long
End Type

Type AtLimit
  V(1 To 16384) As Long
End Type

Type Over
  V(1 To 16385) As Long
End Type

Function MakeUnder(ByVal N As Long) As Under
  MakeUnder.V(16383) = N
End Function

Function MakeAt(ByVal N As Long) As AtLimit
  MakeAt.V(16384) = N
End Function

Function MakeOver(ByVal N As Long) As Over
  MakeOver.V(16385) = N
End Function

Function Test(ByVal Level As Long) As Long
  Dim U As Under
  Dim A As AtLimit
  Dim O As Over
  If (U.V(16383) <> 0) Or (A.V(16384) <> 0) Or (O.V(16385) <> 0) Then Exit Function
  U = MakeUnder(Level)
  A = MakeAt(Level + 1)
  O = MakeOver(Level + 2)
  If Level < 10 Then
    If Test(Level + 1) <> 1 Then Exit Function
  End If
  If (U.V(16383) <> Level) Or (A.V(16384) <> Level + 1) Or (O.V(16385) <> Level + 2) Then Exit Function
  If (Len(U) <> 65532) Or (Len(A) <> 65536) Or (Len(O) <> 65540) Then Exit Function
  If MakeOver(Level).V(16385) + MakeAt(Level).V(16384) <> Level * 2 Then Exit Function
  Test = 1
End Function

Function Main() As Long
  Dim I As Long
  For I = 1 To 500
    If Test(1) <> 1 Then Exit Function
  Next I
  Main = 1
End Function
