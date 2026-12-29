Attribute VB_Name = "Program"
'StrComp with a text comparison ignores the width of characters and the kind of Japanese kana, as Windows'
'CompareString with NORM_IGNOREWIDTH and NORM_IGNOREKANATYPE does: full and half width forms, katakana and hiragana,
'a voiced kana written as one character or as its base and a mark, superscripts, subscripts and circled digits.
'Each line: the pair's number, StrComp by &H409 (English of the USA) and by 1 (the user's regional settings).
Option Explicit

Private Sub Check(ByVal Number As Long, ByVal A As String, ByVal B As String)
  Console.WriteLine CStr(Number) & ": " & CStr(StrComp(A, B, &H409)) & " " & CStr(StrComp(A, B, vbTextCompare))
End Sub

Sub Main()
  Console.Show
  Check 1, ChrW$(&HFF21&) & ChrW$(&HFF22&) & ChrW$(&HFF23&), "abc"
  Check 2, ChrW$(&HFF41&) & ChrW$(&HFF42&) & ChrW$(&HFF43&), "ABC"
  Check 3, ChrW$(&HFF10&) & ChrW$(&HFF19&), "09"
  Check 4, ChrW$(&HFF01&), "!"
  Check 5, ChrW$(&HFF5E&), "~"
  Check 6, ChrW$(&H3000&), " "
  Check 7, "a" & ChrW$(&H3000&) & "b", "a b"
  Check 8, ChrW$(&HFFE0&), ChrW$(&HA2&)
  Check 9, ChrW$(&HFFE5&), ChrW$(&HA5&)
  Check 10, ChrW$(&HFFE6&), ChrW$(&H20A9&)
  Check 11, ChrW$(&HFF3C&), "\"
  Check 12, ChrW$(&HFF71&) & ChrW$(&HFF72&) & ChrW$(&HFF73&), ChrW$(&H3042&) & ChrW$(&H3044&) & ChrW$(&H3046&)
  Check 13, ChrW$(&H30A2&) & ChrW$(&H30A4&) & ChrW$(&H30A6&), ChrW$(&H3042&) & ChrW$(&H3044&) & ChrW$(&H3046&)
  Check 14, ChrW$(&HFF76&) & ChrW$(&HFF9E&), ChrW$(&H30AC&)
  Check 15, ChrW$(&HFF76&) & ChrW$(&HFF9E&), ChrW$(&H304C&)
  Check 16, ChrW$(&HFF76&) & ChrW$(&HFF9E&), ChrW$(&H30AB&) & ChrW$(&H3099&)
  Check 17, ChrW$(&H30AC&), ChrW$(&H304B&) & ChrW$(&H3099&)
  Check 18, ChrW$(&HFF8A&) & ChrW$(&HFF9F&), ChrW$(&H3071&)
  Check 19, ChrW$(&HFF9C&) & ChrW$(&HFF9E&), ChrW$(&H30F7&)
  Check 20, ChrW$(&HFF73&) & ChrW$(&HFF9E&), ChrW$(&H3094&)
  Check 21, ChrW$(&H30F5&), ChrW$(&H3095&)
  Check 22, ChrW$(&HFF9E&), ChrW$(&H309B&)
  Check 23, ChrW$(&HFF70&), ChrW$(&H30FC&)
  Check 24, ChrW$(&HFF61&), ChrW$(&H3002&)
  Check 25, ChrW$(&HB2&), "2"
  Check 26, ChrW$(&H2081&), "1"
  Check 27, ChrW$(&H2460&), "1"
  Check 28, ChrW$(&H1D00&), "a"
  Check 29, ChrW$(&H212A&), "k"
  Check 30, ChrW$(&H30AB&), ChrW$(&H30AC&)
  Check 31, ChrW$(&H304B&), ChrW$(&H304C&)
  Check 32, ChrW$(&H30CF&), ChrW$(&H30D1&)
  Check 33, ChrW$(&HFF42&), "a"
  Check 34, "b", ChrW$(&HFF41&)
  Check 35, ChrW$(&HFF21&) & ChrW$(&HFF22&), "abd"
  Check 36, ChrW$(&H30A2&), ChrW$(&H3044&)
  Check 37, ChrW$(&HFF71&), ChrW$(&HFF72&)
  Check 38, ChrW$(&H3000&), ""
  Check 39, ChrW$(&H30F7&), ChrW$(&H30EF&)
  Check 40, ChrW$(&H304B&) & ChrW$(&HFF70&), ChrW$(&H304B&) & ChrW$(&H30FC&)
  Check 41, ChrW$(&H30AB&) & ChrW$(&H30FD&), ChrW$(&H304B&) & ChrW$(&H309D&)
  Check 42, ChrW$(&H304B&) & ChrW$(&H309D&), ChrW$(&H304B&) & ChrW$(&H304B&)
  Check 43, ChrW$(&H304B&) & ChrW$(&H304B&), ChrW$(&H304B&) & ChrW$(&H309D&)
  Check 44, ChrW$(&H30AB&) & ChrW$(&H30FE&), ChrW$(&H304B&) & ChrW$(&H309E&)
  Check 45, ChrW$(&H304C&) & ChrW$(&H309D&), ChrW$(&H304C&) & ChrW$(&H304B&)
  Check 46, ChrW$(&H304B&) & ChrW$(&H309E&), ChrW$(&H304B&) & ChrW$(&H304C&)
  Check 47, ChrW$(&H304B&) & ChrW$(&H309D&) & ChrW$(&H309D&), ChrW$(&H304B&) & ChrW$(&H304B&) & ChrW$(&H304B&)
End Sub
