Function Main() As Long
  Dim S As String
  Dim T As String
  S = String$(3, 0)
  T = S
  PokeInteger StrPtr(S), 72
  PokeInteger StrPtr(S) + 2, 105
  PokeInteger StrPtr(S) + 4, 33
  If (S = "Hi!") And (T = String$(3, 0)) Then Main = 1
End Function
