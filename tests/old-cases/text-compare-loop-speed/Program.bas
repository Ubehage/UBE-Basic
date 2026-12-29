Attribute VB_Name = "Program"
'Text comparison in a loop that finds match after match (review of 0.0.296): InStr(P + 1, ...) and
'InStrRev(..., P - 1, ...) over a text of 1,000,000 characters with 10,000 matches, and Split and Replace of it, must
'do work in proportion to the text. Until the review each InStr call lowered the whole text (23 s for the loop).
'Each loop must take under 0.5 s; the program prints "fast" or "slow" and the time. Edges then checks the places
'where the text is cut into pieces (4096 characters plus four times the part, then doubled).
Option Explicit

Sub Main()
  Dim Text As String
  Dim I As Long
  Dim P As Long
  Dim N As Long
  Dim T As Double
  Dim Parts() As String
  Console.Show
  Text = String$(1000000, "a")
  For I = 100 To 1000000 Step 100
    Mid$(Text, I, 1) = "X"
  Next I
  Mid$(Text, 50, 1) = ChrW$(223)
  T = Timer
  P = 0
  Do
    P = InStr(P + 1, Text, "x", vbTextCompare)
    If (P = 0) Then Exit Do
    N = N + 1
  Loop
  Report "InStr", N, Timer - T
  T = Timer
  N = 0
  P = Len(Text)
  Do
    P = InStrRev(Text, "x", P, vbTextCompare)
    If (P = 0) Then Exit Do
    N = N + 1
    If (P = 1) Then Exit Do
    P = P - 1
  Loop
  Report "InStrRev", N, Timer - T
  T = Timer
  Parts = Split(Text, "x", -1, vbTextCompare)
  Report "Split", UBound(Parts), Timer - T
  T = Timer
  N = Len(Replace(Text, "x", "##", 1, -1, vbTextCompare))
  Report "Replace", N, Timer - T
  T = Timer
  N = 0
  P = 0
  Do
    P = InStr(P + 1, Text, "SS", vbTextCompare)
    If (P = 0) Then Exit Do
    N = N + P
  Loop
  Report "InStr ligature", N, Timer - T
  Edges
End Sub

'Writes what a loop found and whether it was fast.
Sub Report(ByVal Name As String, ByVal Found As Long, ByVal Seconds As Double)
  If (Seconds < 0.5) Then
    Console.WriteLine Name & ": " & CStr(Found) & " fast"
  Else
    Console.WriteLine Name & ": " & CStr(Found) & " slow " & Format$(Seconds, "0.000") & " s"
  End If
End Sub

'Checks matches at the ends of the pieces the text is made into: a ligature as the last character of the first piece
'(4104 characters for a part of 2), a match that runs past it, and a surrogate pair cut by a start or a piece's
'first character (the pair is lowered as one, so its second half alone is not found).
Sub Edges()
  Dim Text As String
  Text = String$(5000, "a")
  Mid$(Text, 4104, 1) = ChrW$(223)
  Console.WriteLine "edge " & CStr(InStr(1, Text, "SS", vbTextCompare)) & " " & CStr(InStr(1, Text, "sA", vbTextCompare)) & " " & CStr(InStrRev(Text, "aS", -1, vbTextCompare))
  Text = "a" & ChrW$(&HD801&) & ChrW$(&HDC00&) & "b"
  Console.WriteLine "pair " & CStr(InStr(3, Text, ChrW$(&HDC00&), vbTextCompare)) & " " & CStr(InStr(3, Text, ChrW$(&HDC28&), vbTextCompare))
  Text = String$(6000, "a")
  Mid$(Text, 1900, 2) = ChrW$(&HD801&) & ChrW$(&HDC00&)
  Console.WriteLine "pair back " & CStr(InStrRev(Text, ChrW$(&HDC00&), -1, vbTextCompare)) & " " & CStr(InStrRev(Text, ChrW$(&HDC28&), -1, vbTextCompare))
End Sub
