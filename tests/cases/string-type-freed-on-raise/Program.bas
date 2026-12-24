Type TS
  S As String
  More(1) As String
End Type

Private Count As Long

Function Fill() As Long
  Dim X As TS
  Dim R(2) As TS
  X.S = String$(1000, "x")
  X.More(1) = X.S
  R(1) = X
  If Len(R(1).More(1)) = 1000 Then Count = Count + 1
  Err.Raise 5
  Fill = 1
End Function

Function Main() As Long
  On Error Resume Next
  Dim I As Long
  Dim L As Long
  For I = 1 To 500000
    L = Fill()
  Next I
  If Count = 500000 And Err.Number = 5 Then Main = 1
End Function
