Function Main() As Long
  Dim S As String
  Dim T As String
  T = "x"
  T = ""
  If (StrPtr(S) = 0) And (StrPtr(T) <> 0) And (PeekInteger(StrPtr(T)) = 0) And (Len(T) = 0) And (StrPtr("") = StrPtr(T)) Then Main = 1
End Function
