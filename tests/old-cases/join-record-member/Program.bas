Private Type Lines
  Count As Long
  Items() As String
End Type

Private Function Joined(Items() As String) As String
  Joined = Join(Items, "+")
End Function

Function Main() As Long
  Dim State As Lines
  ReDim State.Items(0 To 1)
  State.Items(0) = "p": State.Items(1) = "q"
  If (Join(State.Items, vbLf) <> "p" & vbLf & "q") Then Exit Function
  If (Joined(State.Items) <> "p+q") Then Exit Function
  Main = 1
End Function
