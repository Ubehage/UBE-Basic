Function Main() As Long
  Dim S As String
  S = "x" & ChrW$(&HE9) & ChrW$(&H20AC) & ChrW$(&HFFFF&) & "y"
  If (InStr(S, ChrW$(&H20AC)) = 3) And (InStr(S, ChrW$(&HFFFF&) & "y") = 4) And (InStr(S, ChrW$(&HE8)) = 0) Then Main = 1
End Function
