' Line Input # (T33 part 1): line ends CR LF, LF and CR, a last line without one, empty lines; NUL and Ctrl-Z
' are characters (owner, 2026-12-15). The data files hold their bytes on purpose: UTF-8 (a character outside
' the 16-bit range becomes two units), UTF-8 with its mark (skipped), the PC's code page (here Windows-1252:
' E6 80 is ae and the euro sign), broken UTF-8, sequences too long for their character, a surrogate or past
' U+10FFFF, and a UTF-8 sequence cut off at the end (all three no UTF-8: read in the code page), the UTF-8 mark
' and broken sequences after it (U+FFFD for each), two bytes of the mark alone (the code page), an empty file.
' Each line is shown as its characters' codes.
Option Explicit

Private Function Codes(ByVal Text As String) As String
  Dim Index As Long
  For Index = 1 To Len(Text)
    Codes = Codes & " " & Hex$(AscW(Mid$(Text, Index, 1)) And &HFFFF&)
  Next Index
End Function

Private Sub ShowFile(ByVal Name As String)
  Dim Line As String
  Dim Count As Long
  Open Name For Input As #1
  Console.WriteLine Name & " (" & CStr(LOF(1)) & " bytes)"
  Do While Not EOF(1)
    Line Input #1, Line
    Count = Count + 1
    Console.WriteLine "  " & CStr(Count) & ":" & Codes(Line)
  Loop
  Close #1
End Sub

Sub Main()
  Console.Show
  ShowFile "ends.txt"
  ShowFile "utf8.txt"
  ShowFile "mark.txt"
  ShowFile "ansi.txt"
  ShowFile "broken.txt"
  ShowFile "overlong.txt"
  ShowFile "cut.txt"
  ShowFile "markbad.txt"
  ShowFile "halfmark.txt"
  ShowFile "empty.txt"
End Sub
