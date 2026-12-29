'Text comparison gives its memory back: 200,000 rounds of InStr, InStrRev, Replace, Split and StrComp with
'vbTextCompare in 64 MB. Without memory for the lower-case copy of a text of 40 MB, InStr, InStrRev, Replace and Split
'give error 7 and their statement fails (the variable keeps its value); then text comparison works again.
Function Main() As Long
  Dim N As Long
  Dim Total As Long
  Dim Text As String
  Dim R As String
  Dim P() As String
  For N = 1 To 200000
    Total = Total + InStr(1, "abc" & ChrW$(223) & "d", "SSD", vbTextCompare) + InStrRev("aBcb", "b", -1, vbTextCompare)
    Total = Total + Len(Replace("aBcb", "b", "#", 1, -1, vbTextCompare))
    P = Split("aXbxc", "x", -1, vbTextCompare)
    Total = Total + UBound(P) + StrComp("abc", "ABD", vbTextCompare)
  Next N
  If (Total <> 2600000) Then
    Main = 2
    Exit Function
  End If
  On Error Resume Next
  Text = String$(20000000, "a")
  If (Err.Number <> 0) Then
    Main = 3
    Exit Function
  End If
  N = 7
  N = InStr(1, Text, "B", vbTextCompare)
  If ((Err.Number <> 7) Or (N <> 7)) Then
    Main = 4
    Exit Function
  End If
  Err.Clear
  N = InStrRev(Text, "B", -1, vbTextCompare)
  If ((Err.Number <> 7) Or (N <> 7)) Then
    Main = 5
    Exit Function
  End If
  Err.Clear
  R = "kept"
  R = Replace(Text, "B", "c", 1, -1, vbTextCompare)
  If ((Err.Number <> 7) Or (R <> "kept")) Then
    Main = 6
    Exit Function
  End If
  Err.Clear
  P = Split(Text, "B", -1, vbTextCompare)
  If ((Err.Number <> 7) Or (UBound(P) <> 2)) Then
    Main = 7
    Exit Function
  End If
  Err.Clear
  Text = ""
  If (InStr(1, "aBc", "b", vbTextCompare) = 2) And (Err.Number = 0) Then Main = 1 Else Main = 8
End Function
