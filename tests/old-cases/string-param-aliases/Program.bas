Private G As String
Private Seen As Long

Sub Both(ByRef A As String, ByVal B As String)
  A = "x"
  If A = "x" And B = "s" Then Seen = Seen + 1
End Sub

Sub TwoRefs(ByRef A As String, ByRef B As String)
  A = "x"
  If B = "x" Then Seen = Seen + 2
End Sub

Sub RefGlobal(ByRef A As String)
  G = "changed"
  If A = "changed" Then Seen = Seen + 4
End Sub

Function Main() As Long
  Dim S As String
  S = "s"
  Both S, S
  If S = "x" Then Seen = Seen + 8
  S = "s"
  TwoRefs S, S
  If S = "x" Then Seen = Seen + 16
  G = "g"
  RefGlobal G
  If G = "changed" Then Seen = Seen + 32
  Main = Seen
End Function
