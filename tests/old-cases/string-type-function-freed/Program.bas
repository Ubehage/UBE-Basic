Type TS
  S As String
  L As Long
End Type

Function MakeS(ByVal N As Long) As TS
  On Error Resume Next
  MakeS.S = String$(N, "m")
  MakeS.L = N
End Function

Function Fails(ByVal N As Long) As TS
  Fails.S = String$(N, "f")
  Err.Raise 6
End Function

Function Main() As Long
  On Error Resume Next
  Dim X As TS
  Dim I As Long
  Dim T As LongLong
  For I = 1 To 500000
    X = MakeS(1000)
    T = T + Len(MakeS(1000).S)
    With MakeS(1000)
      T = T + .L
    End With
    X = Fails(1000)
  Next I
  If T = 1000000000 And Len(X.S) = 1000 And Err.Number = 6 Then Main = 1
End Function
