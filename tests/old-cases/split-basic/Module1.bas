Attribute VB_Name = "Module1"
Option Explicit

Private Sub Show(ByVal Title As String, A() As String)
  Dim I As Long
  Dim Line As String

  Line = Title & " -> " & CStr(LBound(A)) & " " & CStr(UBound(A)) & " :"
  For I = LBound(A) To UBound(A)
    Line = Line & " [" & A(I) & "]"
  Next I
  Console.WriteLine Line
End Sub

Private Sub Codes(ByVal Title As String, A() As String)
  Dim I As Long
  Dim J As Long
  Dim Line As String

  Line = Title & " -> " & CStr(UBound(A)) & " :"
  For I = LBound(A) To UBound(A)
    Line = Line & " ["
    For J = 1 To Len(A(I))
      If J > 1 Then Line = Line & " "
      Line = Line & Hex$(AscW(Mid$(A(I), J, 1)))
    Next J
    Line = Line & "]"
  Next I
  Console.WriteLine Line
End Sub

Private Sub Try(ByVal Title As String, ByVal Text As String, ByVal Delimiter As Variant, ByVal Limit As Long)
  Dim A() As String
  On Error GoTo Failed
  A = Split(Text, Delimiter, Limit)
  Show Title, A
  Exit Sub
Failed:
  Console.WriteLine Title & " -> Err " & CStr(Err.Number)
End Sub

Sub Main()
  Dim A() As String
  Dim V As Variant
  Dim W As Variant
  Dim D As Double
  Dim N As Long

  Console.Show
  A = Split("a,b,c", ","): Show "1a", A
  A = Split("a b  c"): Show "1b", A
  A = Split("a<>b<>c", "<>"): Show "1c", A
  A = Split(",a,b", ","): Show "1d", A
  A = Split("a,b,", ","): Show "1e", A
  A = Split("a,,b", ","): Show "1f", A
  A = Split("abc", ","): Show "1g", A
  A = Split(",", ","): Show "1h", A
  A = Split("aaaaa", "aa"): Show "1i", A
  A = Split(" a b "): Show "1k", A
  A = Split("a" & vbCrLf & "b" & vbCrLf, vbCrLf): Show "1m", A
  A = Split("a<>b<", "<>"): Show "1n", A
  A = Split("ab", "abc"): Show "1o", A
  A = Split("abab", "ab"): Show "9f", A
  A = Split(""): Show "2b", A
  A = Split("", ","): Show "2a", A
  A = Split("", ""): Show "2c", A
  A = Split("abc", ""): Show "2d", A
  A = Split(vbNullString, ","): Show "2e", A
  A = Split("a b", vbNullString): Show "2f", A
  Try "2g", "", ",", 0
  Try "2h", "abc", "", 0
  Try "2i", "abc", "", 2
  Try "2j", "", ",", 1
  Try "2k", "", ",", -2
  Try "o11", "", "", 0
  Try "o5", "", "", -2
  Try "3a", "a,b,c,d", ",", 1
  Try "3b", "a,b,c,d", ",", 2
  Try "3c", "a,b,c,d", ",", 3
  Try "3d", "a,b,c,d", ",", 4
  Try "3e", "a,b,c,d", ",", 5
  Try "3g", "a,b,c,d", ",", 2147483647
  Try "3h", "a,b,c,d", ",", 0
  Try "3i", "a,b,c,d", ",", -1
  Try "3j", "a,b,c,d", ",", -2
  Try "3k", "a,b,c,d", ",", -100
  Try "3l", "a,,b,c,", ",", 2
  Try "3m", "a,b,", ",", 2
  Try "3n", "a,b,", ",", 3
  Try "3t", "a b c", " ", 2
  Try "o14", "abc", "x", 0
  D = 2.5: A = Split("a,b,c", ",", D): Show "3o", A
  D = 1.5: A = Split("a,b,c", ",", D): Show "3p", A
  D = -0.5: A = Split("a,b,c", ",", D): Show "3v", A
  D = 0.5: A = Split("a,b,c", ",", D): Show "3w", A
  A = Split("a,b,c", ",", -1, vbBinaryCompare): Show "4b", A
  A = Split("aXbxc", "x"): Show "4a", A
  ReDim A(5 To 7)
  A = Split("a b"): Show "5a", A
  Module2.BaseOne
  On Error Resume Next
  V = Null
  A = Split(V)
  Console.WriteLine "6a Err " & CStr(Err.Number)
  Err.Clear
  A = Split("a b", V)
  Console.WriteLine "6c Err " & CStr(Err.Number)
  Err.Clear
  A = Split("a b", V, -2)
  Console.WriteLine "o10 Err " & CStr(Err.Number)
  Err.Clear
  W = Empty
  A = Split("a b", W)
  Show "6h", A
  A = Split(W)
  Show "6g", A
  V = "a-b-c": W = "-"
  A = Split(V, W): Show "6l", A
  V = True
  A = Split("aTruebFalsec", V): Show "6n", A
  A = Split("ab", 1&): Show "6u", A
  Console.WriteLine "7c " & CStr(UBound(Split("a b c")))
  Console.WriteLine "7d " & Split("a,b", ",")(1)
  Console.WriteLine "7f " & CStr(LBound(Split(""))) & " " & CStr(UBound(Split("")))
  Console.WriteLine "7i " & Join(Split("a,b,,c", ","), "|")
  Console.WriteLine "7p " & Split("a b")(0) & Split("a b")(1)
  N = 0
  N = Len(Split("a,b", ",")(2))
  Console.WriteLine "7e " & CStr(Err.Number)
  Err.Clear
  N = Len(Split("", ",")(0))
  Console.WriteLine "7e3 " & CStr(Err.Number)
  Err.Clear
  On Error GoTo 0
  A = Split(ChrW$(&H3B1) & "," & ChrW$(&H3B2) & ChrW$(&H3B3), ","): Codes "8a", A
  A = Split("a" & ChrW$(&H3B1) & "b" & ChrW$(&H3B1) & ChrW$(&H3B1) & "c", ChrW$(&H3B1)): Codes "8b", A
  A = Split("a" & ChrW$(&H3B1) & "b", ChrW$(&H391)): Codes "8c", A
  A = Split("a" & vbNullChar & "b" & vbNullChar, vbNullChar): Codes "9a", A
  A = Split("a" & vbNullChar & "b c"): Codes "9b", A
  Console.WriteLine "done"
End Sub
