Private Seen As Long

Sub Bump(S As String)
  S = S & "!"
End Sub

Sub BumpBoth(S As String, T As String)
  S = "s"
  If T = "s" Then Seen = Seen + 1
End Sub

Function Main() As Long
  Dim A(2) As String
  A(2) = "xy"
  Bump A(2)
  Bump A(2)
  If A(2) = "xy!!" Then Seen = Seen + 2
  BumpBoth A(0), A(0)
  If A(0) = "s" Then Seen = Seen + 4
  Main = Seen
End Function
