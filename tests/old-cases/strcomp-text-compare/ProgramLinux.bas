Attribute VB_Name = "Program"
'StrComp with a text comparison, Linux: 1 (vbTextCompare) compares by the user's locale (LC_COLLATE, the tests run
'with da_DK.UTF-8) through the C library, a locale ID by the locale of its culture (&H409 by en_US.UTF-8); both texts
'made into what Windows weighs first (lower case, width and kana folded, Windows' expansions spelled out, the character
'0 left out). The pairs of Program.bas but three whose order glibc settles otherwise than Windows: "ab" and "a-b",
'"'a" and "a", and Deseret's capital and small letter (LANGUAGE.md). The result is an Integer (VarType 2).
Option Explicit

Private Sub Pair(ByVal A As String, ByVal B As String)
  Console.WriteLine A & " | " & B & ": " & Result(U(A), U(B), vbTextCompare) & " " & Result(U(A), U(B), &H409) & " " & Result(U(A), U(B), vbBinaryCompare)
End Sub

Private Function Result(ByVal A As String, ByVal B As String, ByVal Compare As Long) As String
  On Error GoTo Failed
  Result = CStr(StrComp(A, B, Compare))
  Exit Function
Failed:
  Result = "error " & CStr(Err.Number)
End Function

Sub Main()
  Dim C As Long
  Dim N As String
  Console.Show
  Pair "a", "A"
  Pair "a", "B"
  Pair "abc", "ABD"
  Pair "aa", "\u00E5"
  Pair "Aarhus", "\u00C5rhus"
  Pair "\u00E6", "ae"
  Pair "\u00C6", "\u00E6"
  Pair "\u00E4", "\u00E6"
  Pair "\u00DF", "ss"
  Pair "\u0153", "oe"
  Pair "\u00E9", "e"
  Pair "a", "\u00E0"
  Pair "z", "\u00E6"
  Pair "\u00F8", "\u00F6"
  Pair "\u00FC", "y"
  Pair "v", "w"
  Pair "a\u0000b", "ab"
  Pair "a", "a\u0000"
  Pair "\u0000b", "a"
  Pair "\u0000", "a"
  Pair "b", "\u0000a"
  Pair "a", "\u0000a"
  Pair "\u0000", "\u0000\u0000"
  Pair "", "\u0000"
  Pair "\u0000", ""
  Pair "a b", "ab"
  Pair "1", "01"
  Pair "\uFF21", "a"
  Pair "\u3042", "\u30A2"
  Pair "\u212A", "k"
  Pair "\u0130", "i"
  Pair "I", "\u0131"
  Pair "", "a"
  Pair "a", ""
  Pair "", ""
  Console.WriteLine "null " & CStr(StrComp(vbNullString, "", 1)) & " " & CStr(StrComp(vbNullString, "a", 1)) & " " & CStr(StrComp("a", vbNullString, 1))
  C = 1
  N = "aBc"
  Console.WriteLine "variable " & CStr(StrComp(N, "ABC", C)) & " " & CStr(StrComp(N, "abd", C)) & " " & CStr(StrComp(N, "ABC", vbTextCompare))
  Console.WriteLine "types " & CStr(VarType(StrComp("a", "b"))) & " " & CStr(VarType(StrComp("a", "b", 1))) & " " & CStr(VarType(StrComp("a", "b", C))) & " " & CStr(VarType(StrComp("a", "b", 0)))
End Sub

'Text from a pattern: \uXXXX is the character of that code.
Private Function U(ByVal S As String) As String
  Dim I As Long
  Dim R As String
  I = 1
  Do While (I <= Len(S))
    If (Mid$(S, I, 2) = "\u") Then
      R = R & ChrW$(CLng("&H" & Mid$(S, I + 2, 4)))
      I = (I + 6)
    Else
      R = R & Mid$(S, I, 1)
      I = (I + 1)
    End If
  Loop
  U = R
End Function

'Text as a pattern: a character outside 32 to 126 is \uXXXX.
Private Function E(ByVal S As String) As String
  Dim I As Long
  Dim C As Long
  Dim R As String
  For I = 1 To Len(S)
    C = (AscW(Mid$(S, I, 1)) And 65535)
    If ((C < 32) Or (C > 126)) Then
      R = R & "\u" & Right$("000" & Hex$(C), 4)
    Else
      R = R & Mid$(S, I, 1)
    End If
  Next I
  E = R
End Function
