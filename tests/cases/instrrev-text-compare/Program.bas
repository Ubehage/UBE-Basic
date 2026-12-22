Attribute VB_Name = "Program"
'InStrRev with its fourth argument, how to compare: 1 (vbTextCompare) by the user's regional settings (Danish on the
'PC where VB6 was measured), another value as that locale (2 included, as VB6 reads it). Case is ignored,
'ligatures are spelled out (U+00DF as "ss"), the search looks in the first Start characters, and the place found
'is the text's own.
Option Explicit

Private Function Back(ByVal A As String, ByVal B As String, ByVal Start As Long, ByVal Compare As Long) As String
  On Error GoTo Failed
  Back = CStr(InStrRev(U(A), U(B), Start, Compare))
  Exit Function
Failed:
  Back = "error " & CStr(Err.Number)
End Function

Private Sub Pair(ByVal A As String, ByVal B As String)
  Console.WriteLine A & " | " & B & ": " & Back(A, B, -1, vbTextCompare) & " " & Back(A, B, -1, &H409) & " " & Back(A, B, -1, vbBinaryCompare)
End Sub

Private Sub Starts(ByVal A As String, ByVal B As String)
  Dim S As Long
  Dim R As String
  For S = -1 To 7
    R = R & " " & Back(A, B, S, vbTextCompare)
  Next S
  Console.WriteLine "starts " & A & " | " & B & ":" & R
End Sub

Private Sub Locale(ByVal L As Long)
  Console.WriteLine "locale " & Hex$(L) & ": " & Back("x\u00E6y", "ae", -1, L) & " " & Back("x\u0153y", "oe", -1, L) & " " & Back("x\u00FEy", "th", -1, L) & " " & Back("x\u00DFy", "ss", -1, L) & " " & Back("x\u00DFy", "sz", -1, L) & " " & Back("xaey", "\u00E6", -1, L)
End Sub

Sub Main()
  Dim C As Long
  Dim V As Variant
  Console.Show
  Pair "aBcB", "b"
  Pair "x\u00DFy", "SS"
  Pair "a\u00DFb\u00DFc", "s"
  Pair "x\u00E6y", "ae"
  Pair "\u03A3\u03C3\u03C2", "\u03C3"
  Pair "\uD801\uDC00", "\uD801\uDC28"
  Pair "abc", ""
  Pair "", "b"
  Starts "a\u00DFb\u00DFc", "s"
  Starts "a\u00DFb\u00DFc", "ss"
  Starts "a\u00DFb\u00DFc", "sb"
  Starts "a\u00DFb\u00DFc", "BS"
  Console.WriteLine "edges " & Back("abc", "", 2, 1) & " " & Back("abc", "", 4, 1) & " " & Back("abc", "B", 4, 1) & " " & Back("abc", "ABC", 2, 1) & " " & Back("abc", "ABC", 3, 1) & " " & Back("a\u00DF", "ASS", -1, 1) & " " & Back("a\u00DF", "AS", 2, 1) & " " & Back("", "b", -1, -1)
  Locale 1
  Locale 2
  Locale &H406
  Locale &H409
  Locale &HC07
  Locale &H1007
  Locale &H1407
  Locale &H400
  C = 1
  V = "aBcb"
  Console.WriteLine "variable " & CStr(InStrRev("aBcB", "b", -1, C)) & " " & CStr(InStrRev(V, "B", 3, C)) & " " & CStr(InStrRev(V, "B", , vbTextCompare))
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
