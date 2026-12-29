Function Main() As Long
  Err.Description = "mine"
  If (Err.Number <> 0) Or (Err.Description <> "mine") Then Exit Function
  Err.Number = 5
  If (Err.Description <> "Invalid procedure call or argument") Then Exit Function
  Err.Description = "five"
  If (Err.Description <> "five") Then Exit Function
  Err.Number = 5
  If (Err.Description <> "five") Then Exit Function
  Err = 5
  If (Err.Description <> "five") Then Exit Function
  Err.Clear
  If (Err.Description <> "") Then Exit Function
  Err.Number = 5
  If (Err.Description <> "Invalid procedure call or argument") Then Exit Function
  Err.Description = "again"
  Err.Number = 6
  Err.Number = 5
  If (Err.Description <> "Invalid procedure call or argument") Then Exit Function
  Main = 1
End Function
