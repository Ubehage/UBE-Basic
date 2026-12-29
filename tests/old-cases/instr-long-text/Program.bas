Function Main() As Long
  Dim S As String
  S = String$(100000, "a") & "b"
  If (InStr(S, String$(50, "a") & "c") <> 0) Then Exit Function
  Main = InStr(S, "ab")
End Function
