Attribute VB_Name = "Program"
'InStr with its fourth argument, how to compare: 1 (vbTextCompare) by the user's regional settings (Danish on the
'PC where VB6 was measured), another value as that locale. Case is ignored, ligatures are spelled out as the
'locale spells them (U+00DF as "ss", U+00E6 as "ae" in English but itself in Danish), and the place found is the
'text's own; starts inside a spelled-out ligature; the binary search (0) keeps case.
Option Explicit

Private Function Find(ByVal Start As Long, ByVal A As String, ByVal B As String, ByVal Compare As Long) As String
  On Error GoTo Failed
  Find = CStr(InStr(Start, U(A), U(B), Compare))
  Exit Function
Failed:
  Find = "error " & CStr(Err.Number)
End Function

Private Sub Pair(ByVal A As String, ByVal B As String)
  Console.WriteLine A & " | " & B & ": " & Find(1, A, B, vbTextCompare) & " " & Find(1, A, B, &H409) & " " & Find(1, A, B, vbBinaryCompare)
End Sub

Private Sub Starts(ByVal A As String, ByVal B As String)
  Dim S As Long
  Dim R As String
  For S = 1 To 7
    R = R & " " & Find(S, A, B, vbTextCompare)
  Next S
  Console.WriteLine "starts " & A & " | " & B & ":" & R
End Sub

Private Sub Locale(ByVal L As Long)
  Console.WriteLine "locale " & Hex$(L) & ": " & Find(1, "x\u00E6y", "ae", L) & " " & Find(1, "x\u0153y", "oe", L) & " " & Find(1, "x\u00FEy", "th", L) & " " & Find(1, "x\u00DFy", "ss", L) & " " & Find(1, "x\u00DFy", "sz", L) & " " & Find(1, "xaey", "\u00E6", L)
End Sub

Sub Main()
  Dim C As Long
  Dim V As Variant
  Dim W As Variant
  Console.Show
  Pair "aBc", "b"
  Pair "a", "A"
  Pair "x\u00DFy", "ss"
  Pair "Stra\u00DFe", "SS"
  Pair "a\u00DFb\u00DFc", "s"
  Pair "a\u00DFb\u00DFc", "sb"
  Pair "a\u00DFb\u00DFc", "bs"
  Pair "\u00DF\u00DF", "ss"
  Pair "x\u00DF\u00DFy", "sss"
  Pair "ab", "a\u00DF"
  Pair "a\u00DF", "ASSS"
  Pair "\u00E6bler og \u00C6BLER", "\u00E6b"
  Pair "x\u00E6y", "ae"
  Pair "\u0153uvre", "oeu"
  Pair "\u00C5\u00E5\u00C5", "\u00E5"
  Pair "\u03A3\u03C3\u03C2", "\u03C3"
  Pair "\uD801\uDC00", "\uD801\uDC28"
  Pair "\u212A", "k"
  Pair "\uFF21", "a"
  Pair "\u3042", "\u30A2"
  Pair "a\u0000b", "ab"
  Pair "abc", "ABCD"
  Pair "abc", ""
  Pair "", "b"
  Pair "", ""
  Starts "a\u00DFb\u00DFc", "s"
  Starts "a\u00DFb\u00DFc", "ss"
  Starts "a\u00DFb\u00DFc", "B"
  Starts "a\u00DFb\u00DFc", "SC"
  Console.WriteLine "edges " & Find(5, "abc", "", 1) & " " & Find(4, "abc", "", 1) & " " & Find(5, "abc", "B", 1) & " " & Find(0, "abc", "", 1) & " " & Find(0, "", "b", 1) & " " & Find(0, "abc", "b", 1)
  Locale 1
  Locale &H406
  Locale &H409
  Locale &H407
  Locale &H40C
  Locale &HC07
  Locale &H405
  Locale &H41F
  Locale &H1007
  Locale &H400
  Locale &H7F
  Locale &H419
  C = 1
  Console.WriteLine "variable " & CStr(InStr(1, "aBc", "b", C)) & " " & CStr(InStr(2, "aBcB", "b", C))
  V = "aBc"
  W = "B"
  Console.WriteLine "variant " & CStr(InStr(1, V, "b", 1)) & " " & CStr(InStr(1, V, W, C)) & " " & CStr(InStr(V, "b")) & " " & CStr(VarType(InStr(1, V, "b", 1)))
  V = Null
  Console.WriteLine "null " & CStr(IsNull(InStr(1, V, "b", 1))) & " " & CStr(IsNull(InStr(1, "abc", V, 1)))
  Console.WriteLine "types " & CStr(VarType(InStr(1, "abc", "b", 1))) & " " & CStr(VarType(InStr(1, "abc", "b", C))) & " " & CStr(VarType(InStr(1, "abc", "b", 0)))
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
