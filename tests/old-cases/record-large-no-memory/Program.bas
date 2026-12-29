Type Giant
  Name As String
  Data(1 To 300000000) As Long
End Type

Private Reached As Long

Sub UseIt()
  Dim G As Giant
  G.Data(5) = 1
  Reached = Reached + 1
End Sub

Function MakeGiant() As Giant
  MakeGiant.Data(1) = 1
End Function

Sub CallIt()
  Dim N As Long
  N = MakeGiant().Data(1)
  Reached = Reached + 1
End Sub

Function Main() As Long
  Dim A As Long, B As Long, C As Long
  On Error Resume Next
  UseIt
  A = Err.Number
  Err.Clear
  CallIt
  B = Err.Number
  Err.Clear
  UseIt
  C = Err.Number
  Main = A * 100 + B * 10 + C + Reached * 1000
End Function
