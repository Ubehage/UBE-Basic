Function Main() As Long
  Dim A As String
  Dim B As String
  A = "a"
  B = "b"
  Main = (StrComp(A, B) + 1) + (StrComp(B, A, vbBinaryCompare) + 1) * 3 + (StrComp("a", A, 0) + 1) * 9
  Main = Main + (StrComp("a", "") + 1) * 27 + (StrComp("", A) + 1) * 81 + (StrComp("A", "a", vbBinaryCompare) + 1) * 243
  Main = Main + (StrComp("ab", A) + 1) * 729 + (StrComp(ChrW$(&HE9), "z") + 1) * 2187 + (StrComp(ChrW$(&HFFFF&), A & "") + 1) * 6561
  Main = Main + (StrComp(ChrW$(&HD800&), ChrW$(&HFFFF&)) + 1) * 19683
  If (StrComp("", "") <> 0) Then Main = -1
End Function
